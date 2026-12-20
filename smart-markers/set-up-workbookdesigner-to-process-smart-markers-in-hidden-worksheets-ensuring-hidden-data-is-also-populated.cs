// Title: How to use Aspose.Cells WorkbookDesigner to process smart markers in hidden worksheets in C#
// Common Searches: Aspose.Cells C# process smart markers on hidden worksheets | WorkbookDesigner Process(true) to include hidden sheets example | populate hidden Excel sheet smart markers using a DataSet with Aspose.Cells | update formulas that reference hidden worksheets in Aspose.Cells | load template with hidden sheets and fill smart markers in C#
// Tags: WorkbookDesigner hidden sheet processing | smart markers dataset binding Aspose.Cells | update reference hidden sheet Aspose.Cells | C# populate hidden sheet smart markers | Aspose.Cells hidden sheet support

using System;
using System.Data;
using Aspose.Cells;

// Demonstrates loading an Excel template, creating a DataSet with Sales and Employees tables, binding it to WorkbookDesigner, enabling UpdateReference, processing smart markers on both visible and hidden worksheets using Process(true), and saving the populated workbook.
class Program
{
    static void Main()
    {
        // Paths to the template and the output workbook.
        // Ensure that "TemplateWithHiddenSheets.xlsx" exists in the same folder as the executable.
        string templatePath = "TemplateWithHiddenSheets.xlsx";
        string outputPath = "ProcessedWorkbook.xlsx";

        // Load the template workbook.
        Workbook workbook;
        try
        {
            workbook = new Workbook(templatePath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error loading template workbook: {ex.Message}");
            return;
        }

        // ------------------------------------------------------------
        // Build the data source that matches the smart markers in the workbook.
        // ------------------------------------------------------------
        DataSet dataSet = new DataSet();

        // Example DataTable: Sales
        DataTable salesTable = new DataTable("Sales");
        salesTable.Columns.Add("Year", typeof(int));
        salesTable.Columns.Add("Amount", typeof(double));
        salesTable.Rows.Add(2020, 1500.0);
        salesTable.Rows.Add(2021, 2100.5);
        salesTable.Rows.Add(2022, 1800.75);
        dataSet.Tables.Add(salesTable);

        // Example DataTable: Employees
        DataTable empTable = new DataTable("Employees");
        empTable.Columns.Add("Name", typeof(string));
        empTable.Columns.Add("Department", typeof(string));
        empTable.Rows.Add("Alice", "HR");
        empTable.Rows.Add("Bob", "IT");
        empTable.Rows.Add("Charlie", "Finance");
        dataSet.Tables.Add(empTable);

        // ------------------------------------------------------------
        // Set up WorkbookDesigner to process smart markers, including hidden worksheets.
        // ------------------------------------------------------------
        WorkbookDesigner designer = new WorkbookDesigner
        {
            Workbook = workbook
        };

        // Bind the DataSet as the data source for smart markers.
        designer.SetDataSource(dataSet);

        // Ensure that formulas referencing hidden worksheets are updated.
        designer.UpdateReference = true;

        // Process smart markers. The boolean parameter 'true' tells the designer
        // to also process smart markers that reside in hidden worksheets.
        try
        {
            designer.Process(true);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error during smart marker processing: {ex.Message}");
            return;
        }

        // ------------------------------------------------------------
        // Save the processed workbook.
        // ------------------------------------------------------------
        try
        {
            designer.Workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook successfully processed and saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error saving workbook: {ex.Message}");
        }
    }
}

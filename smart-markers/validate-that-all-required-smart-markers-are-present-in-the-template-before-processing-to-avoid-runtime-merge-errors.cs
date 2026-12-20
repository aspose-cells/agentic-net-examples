// Title: C# code to validate that all required smart markers exist in an Excel template before processing with Aspose.Cells .NET
// Common Searches: C# check missing smart markers in an Aspose.Cells Excel template before processing | how to abort Aspose.Cells smart marker merge when data columns are not present | retrieve list of smart marker names from a workbook using WorkbookDesigner GetSmartMarkers | validate DataTable columns against smart markers in an Aspose.Cells template | prevent runtime errors caused by unmatched smart markers in Aspose.Cells .NET
// Tags: smart marker validation Aspose.Cells | WorkbookDesigner GetSmartMarkers C# | Excel template smart marker verification | data table column to smart marker mapping | prevent smart marker merge errors .NET

using System;
using System.Data;
using System.IO;
using System.Linq;
using Aspose.Cells;

// The example loads an Excel template, extracts all smart marker names with WorkbookDesigner.GetSmartMarkers(), compares them to the column names of a DataTable, aborts processing if any required marker is missing, and otherwise binds the data source, processes the smart markers, and saves the resulting workbook.
class Program
{
    static void Main(string[] args)
    {
        // Paths – adjust as needed
        const string templatePath = "Template.xlsx";
        const string outputPath = "Result.xlsx";

        // ------------------------------------------------------------
        // 1. Load the template workbook that contains smart markers
        // ------------------------------------------------------------
        if (!File.Exists(templatePath))
        {
            Console.WriteLine($"Template file not found: '{templatePath}'.");
            return;
        }

        Workbook workbook;
        try
        {
            workbook = new Workbook(templatePath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to load template '{templatePath}': {ex.Message}");
            return;
        }

        // ------------------------------------------------------------
        // 2. Prepare a data source (DataTable) that will be merged
        // ------------------------------------------------------------
        DataTable data = new DataTable("Employees");
        data.Columns.Add("Name", typeof(string));
        data.Columns.Add("Age", typeof(int));
        data.Columns.Add("Department", typeof(string));

        // Sample rows
        data.Rows.Add("John Doe", 30, "Finance");
        data.Rows.Add("Alice Smith", 27, "HR");

        // ------------------------------------------------------------
        // 3. Retrieve all smart marker names from the template
        // ------------------------------------------------------------
        WorkbookDesigner designer = new WorkbookDesigner(workbook);
        string[] smartMarkerNames;
        try
        {
            // Correct API name is GetSmartMarkers()
            smartMarkerNames = designer.GetSmartMarkers();
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error retrieving smart markers: {ex.Message}");
            return;
        }

        Console.WriteLine("Smart markers found in template:");
        foreach (var name in smartMarkerNames)
            Console.WriteLine($"  {name}");

        // ------------------------------------------------------------
        // 4. Validate that every column required by the data source
        //    has a corresponding smart marker in the template.
        // ------------------------------------------------------------
        var missingMarkers = data.Columns
                                 .Cast<DataColumn>()
                                 .Select(col => col.ColumnName)
                                 .Where(colName => !smartMarkerNames.Contains(colName, StringComparer.OrdinalIgnoreCase))
                                 .ToList();

        if (missingMarkers.Any())
        {
            Console.WriteLine("\nValidation failed – the following data fields have no matching smart markers:");
            foreach (var field in missingMarkers)
                Console.WriteLine($"  {field}");

            Console.WriteLine("\nProcessing aborted to avoid runtime merge errors.");
            return;
        }

        // ------------------------------------------------------------
        // 5. All required markers are present – bind the data source
        // ------------------------------------------------------------
        try
        {
            designer.SetDataSource(data);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to set data source: {ex.Message}");
            return;
        }

        // ------------------------------------------------------------
        // 6. Process the smart markers
        // ------------------------------------------------------------
        try
        {
            designer.Process();
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error during smart marker processing: {ex.Message}");
            return;
        }

        // ------------------------------------------------------------
        // 7. Save the result workbook
        // ------------------------------------------------------------
        try
        {
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"\nWorkbook processed successfully and saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook: {ex.Message}");
        }
    }
}

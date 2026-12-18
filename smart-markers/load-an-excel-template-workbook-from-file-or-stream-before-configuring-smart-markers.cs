// Title: Load an Excel template workbook from a file or stream and process smart markers with Aspose.Cells for .NET (C#)
// Common Searches: C# load Excel template using FileStream for Aspose.Cells smart markers | Aspose.Cells WorkbookDesigner process smart markers after loading workbook from file | How to bind a DataTable to smart markers in Aspose.Cells C# example | Set variables worksheet name in WorkbookDesigner for smart marker templates | Save processed smart marker workbook as XLSX with Aspose.Cells .NET
// Tags: load workbook from filestream Aspose.Cells | WorkbookDesigner process smart markers | bind datatable to smart markers Aspose.Cells | variables worksheet configuration WorkbookDesigner | save workbook as xlsx Aspose.Cells

using System;
using System.Data;
using System.IO;
using Aspose.Cells;

// The example verifies the template file, loads it into a Workbook via a FileStream, creates a DataTable with product data, configures WorkbookDesigner (including the variables worksheet), binds the DataTable as the data source, processes the smart markers, and saves the resulting workbook as an XLSX file.
class Program
{
    static void Main()
    {
        // Path to the Excel template that contains smart markers
        const string templatePath = "Template.xlsx";

        // Verify that the template file exists
        if (!File.Exists(templatePath))
        {
            Console.WriteLine($"Error: Template file '{templatePath}' was not found.");
            return;
        }

        // Load the workbook from the file (using a FileStream)
        Workbook workbook;
        try
        {
            using (FileStream stream = new FileStream(templatePath, FileMode.Open, FileAccess.Read))
            {
                workbook = new Workbook(stream);
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error loading workbook: {ex.Message}");
            return;
        }

        // ------------------------------------------------------------
        // Prepare a data source for the smart markers.
        // In this example we create a DataTable with product information.
        // ------------------------------------------------------------
        DataTable productsTable = new DataTable("Products");
        productsTable.Columns.Add("Name", typeof(string));
        productsTable.Columns.Add("Price", typeof(double));

        productsTable.Rows.Add("Apple", 1.20);
        productsTable.Rows.Add("Banana", 0.80);
        productsTable.Rows.Add("Orange", 1.50);

        // ------------------------------------------------------------
        // Configure the WorkbookDesigner (smart marker engine)
        // ------------------------------------------------------------
        WorkbookDesigner designer = new WorkbookDesigner(workbook);

        // If the template uses a separate worksheet for variable smart markers,
        // set its name here (the worksheet must exist in the template).
        // Example: a sheet named "Variables" containing markers like &=$VariableName
        designer.VariablesWorksheetName = "Variables";

        // Bind the DataTable to the designer. The table name ("Products") is used
        // in the smart marker syntax, e.g., &Products.Name, &Products.Price
        designer.SetDataSource(productsTable);

        // Process the smart markers – this replaces the markers with actual data.
        try
        {
            designer.Process();
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error processing smart markers: {ex.Message}");
            return;
        }

        // ------------------------------------------------------------
        // Save the resulting workbook
        // ------------------------------------------------------------
        const string outputPath = "Output.xlsx";
        try
        {
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Success: Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error saving workbook: {ex.Message}");
        }
    }
}

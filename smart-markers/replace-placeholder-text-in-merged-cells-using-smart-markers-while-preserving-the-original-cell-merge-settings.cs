// Title: C# WorkbookDesigner example: replace smart markers in merged Excel cells while preserving merge settings with Aspose.Cells
// Common Searches: aspnet c# preserve merged cells after processing smart markers with Aspose.Cells | how to replace smart marker &=Name in a merged range using WorkbookDesigner | Aspose.Cells keep cell merges when using smart markers in C# | replace placeholders in merged Excel cells using DataTable binding in Aspose.Cells | WorkbookDesigner process smart markers without breaking merged regions C#
// Tags: WorkbookDesigner smart marker replacement | maintain cell merge Aspose.Cells | C# merged region smart markers | DataTable binding WorkbookDesigner | Aspose.Cells smart marker processing

using System;
using System.Data;
using Aspose.Cells;

// The sample creates a template workbook, merges specific cell ranges, inserts smart markers (e.g., "&=Name"), binds a DataTable as the data source, processes the markers with WorkbookDesigner, confirms that the merged regions remain intact, outputs the replaced values, and saves the resulting workbook.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a template workbook with a merged cell containing a smart marker.
            // -----------------------------------------------------------------
            Workbook templateWorkbook = new Workbook();
            Worksheet templateSheet = templateWorkbook.Worksheets[0];
            templateSheet.Name = "Template";

            // Merge cells A1:C1
            templateSheet.Cells.Merge(0, 0, 1, 3); // Row 0, Column 0, 1 row, 3 columns

            // Place a smart marker in the first cell of the merged region.
            // The marker syntax "&=FieldName" tells WorkbookDesigner to replace it with the field value.
            templateSheet.Cells["A1"].PutValue("&=Name");

            // Optionally, add another merged region to demonstrate multiple replacements.
            templateSheet.Cells.Merge(2, 0, 1, 4); // D3:G3 (row index 2)
            templateSheet.Cells["A3"].PutValue("&=Title");

            // Save the template for reference (optional)
            // templateWorkbook.Save("Template.xlsx", SaveFormat.Xlsx);

            // -----------------------------------------------------------------
            // 2. Prepare data source (DataTable) that matches the smart markers.
            // -----------------------------------------------------------------
            DataTable dt = new DataTable("Data");
            dt.Columns.Add("Name", typeof(string));
            dt.Columns.Add("Title", typeof(string));

            DataRow row = dt.NewRow();
            row["Name"] = "John Doe";
            row["Title"] = "Senior Engineer";
            dt.Rows.Add(row);

            // -----------------------------------------------------------------
            // 3. Use WorkbookDesigner to process smart markers.
            // -----------------------------------------------------------------
            WorkbookDesigner designer = new WorkbookDesigner(templateWorkbook);

            // Bind the DataTable to the designer. The name "Data" is optional; if omitted,
            // the designer uses the table name from the DataTable.
            designer.SetDataSource(dt);

            // Process the smart markers. This will replace the placeholders while
            // preserving the original merge settings.
            designer.Process();

            // -----------------------------------------------------------------
            // 4. Verify that the merged cells are still merged after processing.
            // -----------------------------------------------------------------
            // The merged region information is stored in the Cells collection.
            // We'll output the merge status to the console.
            Console.WriteLine("Merged regions after processing:");
            foreach (CellArea area in templateSheet.Cells.MergedCells)
            {
                Console.WriteLine($"Start: ({area.StartRow}, {area.StartColumn}) " +
                                  $"End: ({area.EndRow}, {area.EndColumn})");
            }

            // Also display the replaced values.
            Console.WriteLine("\nReplaced values:");
            Console.WriteLine($"A1: {templateSheet.Cells["A1"].StringValue}");
            Console.WriteLine($"A3: {templateSheet.Cells["A3"].StringValue}");

            // -----------------------------------------------------------------
            // 5. Save the resulting workbook.
            // -----------------------------------------------------------------
            string outputPath = "MergedSmartMarkersResult.xlsx";
            templateWorkbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"\nWorkbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}

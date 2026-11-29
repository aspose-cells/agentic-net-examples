// Title: Set a PivotTable to Compact Layout in C# using Aspose.Cells ShowInCompactForm
// Common Searches: C# Aspose.Cells how to enable compact view for an existing pivot table | change pivot table layout to compact style using Aspose.Cells | apply compact form to a pivot table and refresh data in .NET | example code for compact pivot layout with Aspose.Cells | set pivot table to compact mode programmatically in C#
// Tags: Aspose.Cells ShowInCompactForm | pivot table compact layout C# | modify pivot table layout Aspose.Cells | refresh pivot table data Aspose.Cells | sample workbook with pivot Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The example loads a workbook (or creates a sample one), finds the first PivotTable, applies the compact layout via ShowInCompactForm, refreshes and recalculates the pivot data, and saves the updated file as OutputPivot_Compact.xlsx.
class Program
{
    static void Main(string[] args)
    {
        string inputPath = "InputPivot.xlsx";
        string outputPath = "OutputPivot_Compact.xlsx";

        Workbook workbook = null;
        try
        {
            if (System.IO.File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from '{inputPath}'.");
            }
            else
            {
                Console.WriteLine($"Input file '{inputPath}' not found. Creating a sample workbook with a pivot table.");
                workbook = CreateSampleWorkbook();
            }

            // Locate the first pivot table in the workbook
            PivotTable pivot = FindFirstPivotTable(workbook);
            if (pivot == null)
            {
                Console.WriteLine("No pivot table found in the workbook.");
                return;
            }

            // Apply Compact layout
            pivot.ShowInCompactForm();
            Console.WriteLine("Applied Compact layout to the pivot table.");

            // Refresh and calculate the pivot table data
            pivot.RefreshData();
            pivot.CalculateData();

            // Save the modified workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("Error: " + ex.Message);
        }
        finally
        {
            workbook?.Dispose();
        }
    }

    // Creates a workbook with sample data and a pivot table
    static Workbook CreateSampleWorkbook()
    {
        Workbook wb = new Workbook();
        Worksheet dataSheet = wb.Worksheets[0];
        Cells cells = dataSheet.Cells;

        // Header
        cells["A1"].PutValue("Category");
        cells["B1"].PutValue("Product");
        cells["C1"].PutValue("Sales");

        // Sample rows
        var rows = new (string Category, string Product, double Sales)[]
        {
            ("Electronics", "Laptop", 1200),
            ("Electronics", "Phone", 800),
            ("Furniture", "Chair", 150),
            ("Furniture", "Table", 300)
        };

        for (int i = 0; i < rows.Length; i++)
        {
            cells[i + 2, 0].PutValue(rows[i].Category);
            cells[i + 2, 1].PutValue(rows[i].Product);
            cells[i + 2, 2].PutValue(rows[i].Sales);
        }

        // Add a worksheet to host the pivot table
        Worksheet pivotSheet = wb.Worksheets.Add("Pivot");
        PivotTableCollection pivots = pivotSheet.PivotTables;
        int pivotIndex = pivots.Add("=Sheet1!A1:C5", "A3", "PivotTable1");
        PivotTable pivot = pivots[pivotIndex];

        // Configure fields
        pivot.AddFieldToArea(PivotFieldType.Row, "Category");
        pivot.AddFieldToArea(PivotFieldType.Row, "Product");
        pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

        // Initial refresh
        pivot.RefreshData();
        pivot.CalculateData();

        return wb;
    }

    // Returns the first PivotTable found in any worksheet, or null if none exist
    static PivotTable FindFirstPivotTable(Workbook wb)
    {
        foreach (Worksheet ws in wb.Worksheets)
        {
            if (ws.PivotTables.Count > 0)
                return ws.PivotTables[0];
        }
        return null;
    }
}

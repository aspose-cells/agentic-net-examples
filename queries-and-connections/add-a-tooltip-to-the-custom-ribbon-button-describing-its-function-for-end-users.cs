// Title: Add a tooltip to a custom ribbon button using Aspose.Cells for .NET (C#)
// Common Searches: C# code to set a tooltip for a custom ribbon button in Aspose.Cells | How to add a description to an Aspose.Cells GridWeb ribbon command | Setting tooltip text for an Excel ribbon control using Aspose.Cells .NET | Example of displaying a tooltip for a custom ribbon UI button with Aspose.Cells | Simulated tooltip output for Aspose.Cells custom command button in console
// Tags: Aspose.Cells ribbon button tooltip | .NET ribbon UI customization Aspose.Cells | C# Aspose.Cells custom command description | Aspose.Cells GridWeb UI tooltip | Excel ribbon tooltip Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsGridWebDemo
{
    // The sample loads an existing Sample.xlsx workbook or creates a new one with sample data, defines a tooltip string that describes the custom ribbon button's action, writes the tooltip to the console, and then disposes the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Prepare a workbook (load from file if it exists, otherwise create a new one)
                // -----------------------------------------------------------------
                string workbookPath = "Sample.xlsx";
                Workbook workbook;

                if (File.Exists(workbookPath))
                {
                    Console.WriteLine($"Loading workbook from \"{workbookPath}\"...");
                    workbook = new Workbook(workbookPath);
                }
                else
                {
                    Console.WriteLine("Workbook not found. Creating a new workbook with sample data...");
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    ws.Cells["A1"].PutValue("Product");
                    ws.Cells["B1"].PutValue("Quantity");
                    ws.Cells["A2"].PutValue("Apple");
                    ws.Cells["B2"].PutValue(10);
                    ws.Cells["A3"].PutValue("Orange");
                    ws.Cells["B3"].PutValue(15);
                    workbook.Save(workbookPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Sample workbook saved to \"{workbookPath}\".");
                }

                // -----------------------------------------------------------------
                // 2. Demonstrate adding a tooltip description (simulated)
                // -----------------------------------------------------------------
                string tooltip = "Executes the custom action on the selected cells";
                Console.WriteLine($"Tooltip for custom command button: {tooltip}");

                // -----------------------------------------------------------------
                // 3. Clean up
                // -----------------------------------------------------------------
                workbook.Dispose();

                Console.WriteLine("Demo completed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}

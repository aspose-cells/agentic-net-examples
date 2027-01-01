// Title: How to inject runtime values into Aspose.Cells smart markers using WorkbookDesigner.SetDataSource in C#
// Common Searches: C# example of using WorkbookDesigner.SetDataSource to bind variables to smart markers | Aspose.Cells set smart marker values at runtime before formula calculation | Inject product name, price, and quantity into smart markers with SetDataSource | Calculate total column after processing smart markers in Aspose.Cells .NET | Save workbook after updating smart markers with runtime data in C#
// Tags: WorkbookDesigner SetDataSource smart markers | Aspose.Cells runtime variable injection C# | smart marker formula recalculation Aspose.Cells | save workbook with injected smart marker values | C# Aspose.Cells smart marker processing

using System;
using Aspose.Cells;

namespace SmartMarkerSetVariableDemo
{
    // This C# demo creates a workbook, places smart markers for product, price, and quantity, injects runtime values using WorkbookDesigner.SetDataSource, processes the markers, recalculates formulas to compute totals, and saves the result as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and add a template worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet templateSheet = workbook.Worksheets[0];
                templateSheet.Name = "Template";

                // Header row
                templateSheet.Cells["A1"].PutValue("Product");
                templateSheet.Cells["B1"].PutValue("Price");
                templateSheet.Cells["C1"].PutValue("Quantity");
                templateSheet.Cells["D1"].PutValue("Total");

                // Data rows using smart markers.
                // The smart markers will be replaced by the values supplied via SetDataSource.
                templateSheet.Cells["A2"].PutValue("&=ProductName");
                templateSheet.Cells["B2"].PutValue("&=Price");
                templateSheet.Cells["C2"].PutValue("&=Quantity");

                // Formula that uses the values injected by SetDataSource.
                // Smart markers can be part of a formula; they will be replaced before calculation.
                templateSheet.Cells["D2"].Formula = "=B2*C2";

                // -----------------------------------------------------------------
                // 2. Create a WorkbookDesigner instance to work with smart markers.
                // -----------------------------------------------------------------
                WorkbookDesigner designer = new WorkbookDesigner(workbook);

                // -----------------------------------------------------------------
                // 3. Inject runtime values using SetDataSource (variable binding).
                //    These values will replace the corresponding smart markers.
                // -----------------------------------------------------------------
                designer.SetDataSource("ProductName", "Apple");
                designer.SetDataSource("Price", 3.75);
                designer.SetDataSource("Quantity", 12);

                // Process the smart markers – they are replaced with the values above.
                designer.Process();

                // -----------------------------------------------------------------
                // 4. Calculate formulas after processing so that the "Total" column
                //    reflects the injected values.
                // -----------------------------------------------------------------
                workbook.CalculateFormula();

                // -----------------------------------------------------------------
                // 5. Save the resulting workbook.
                // -----------------------------------------------------------------
                string outputPath = "SmartMarkerSetVariableResult.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Resulting values:");
                Console.WriteLine($"Product : {templateSheet.Cells["A2"].StringValue}");
                Console.WriteLine($"Price   : {templateSheet.Cells["B2"].DoubleValue}");
                Console.WriteLine($"Quantity: {templateSheet.Cells["C2"].IntValue}");
                Console.WriteLine($"Total   : {templateSheet.Cells["D2"].DoubleValue}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}

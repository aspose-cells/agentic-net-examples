// Title: Load an .xls workbook with Aspose.Cells for .NET and enumerate Power Query formulas via the DataMashup property
// Common Searches: C# load .xls file using Aspose.Cells and get Power Query formulas | How to access DataMashup and list PowerQueryFormulaCollection in Aspose.Cells .NET | Example of enumerating Power Query formulas from an XLS workbook with Aspose.Cells | Aspose.Cells retrieve DataMashup Power Query definitions in C# | Saving an XLS workbook after reading DataMashup with Aspose.Cells
// Tags: Aspose.Cells load xls workbook C# | DataMashup property access Aspose.Cells | PowerQueryFormulaCollection enumeration | retrieve Power Query formulas Aspose.Cells | save workbook with XlsSaveOptions C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.QueryTables;

namespace AsposeCellsDataMashupDemo
{
    // The sample creates a simple XLS file if missing, loads it with Aspose.Cells' Workbook class, accesses the DataMashup property, enumerates the PowerQueryFormulaCollection to display each formula's details, and finally saves the workbook using XlsSaveOptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the XLS workbook. Adjust as needed.
            string workbookPath = "sample.xls";

            try
            {
                // Ensure the workbook exists. If not, create a simple one and save as XLS.
                if (!File.Exists(workbookPath))
                {
                    Console.WriteLine($"File \"{workbookPath}\" not found. Creating a new workbook.");

                    Workbook newWorkbook = new Workbook();
                    Worksheet ws = newWorkbook.Worksheets[0];

                    // Populate some sample data (no Power Query formulas will be present).
                    ws.Cells["A1"].PutValue("Product");
                    ws.Cells["B1"].PutValue("Quantity");
                    ws.Cells["A2"].PutValue("Apple");
                    ws.Cells["B2"].PutValue(10);
                    ws.Cells["A3"].PutValue("Orange");
                    ws.Cells["B3"].PutValue(15);

                    // Save as XLS using XlsSaveOptions.
                    XlsSaveOptions saveOptions = new XlsSaveOptions();
                    newWorkbook.Save(workbookPath, saveOptions);

                    Console.WriteLine($"Created workbook saved to \"{workbookPath}\".");
                }

                // Load the XLS workbook.
                Console.WriteLine($"Loading workbook \"{workbookPath}\"...");
                Workbook workbook = new Workbook(workbookPath);

                // Access the DataMashup property.
                DataMashup dataMashup = workbook.DataMashup;
                if (dataMashup == null)
                {
                    Console.WriteLine("DataMashup property returned null.");
                }
                else
                {
                    // Retrieve Power Query formulas collection.
                    PowerQueryFormulaCollection formulas = dataMashup.PowerQueryFormulas;

                    Console.WriteLine($"Number of Power Query formulas in the workbook: {formulas.Count}");

                    // Iterate and display basic information for each formula.
                    for (int i = 0; i < formulas.Count; i++)
                    {
                        PowerQueryFormula formula = formulas[i];
                        Console.WriteLine($"--- Formula #{i + 1} ---");
                        Console.WriteLine($"Name: {formula.Name}");
                        Console.WriteLine($"Group: {formula.GroupName}");
                        Console.WriteLine($"Type: {formula.Type}");
                        Console.WriteLine($"Definition: {formula.FormulaDefinition}");
                        Console.WriteLine($"Description: {formula.Description}");
                        Console.WriteLine($"Items count: {formula.PowerQueryFormulaItems.Count}");
                    }
                }

                // Optionally, save the workbook again (no changes made in this demo).
                string outputPath = "output.xls";
                XlsSaveOptions outOptions = new XlsSaveOptions();
                workbook.Save(outputPath, outOptions);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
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

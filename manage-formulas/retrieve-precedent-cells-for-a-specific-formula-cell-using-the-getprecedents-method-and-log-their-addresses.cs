// Title: Retrieve precedent cell addresses for a formula using Aspose.Cells GetPrecedents in C#
// Common Searches: C# Aspose.Cells get precedent cells for a formula and print their addresses | how to enumerate formula precedents with Aspose.Cells in .NET | using Aspose.Cells GetPrecedents to list dependent ranges in a workbook | log cell references returned by GetPrecedents in an Aspose.Cells C# project | retrieve external link precedents with Aspose.Cells GetPrecedents method
// Tags: Aspose.Cells GetPrecedents usage | enumerate formula precedents C# | ReferredAreaCollection address formatting | log precedent cell ranges Aspose.Cells | calculate formulas before retrieving precedents Aspose.Cells

using System;
using System.Text;
using Aspose.Cells;

namespace PrecedentsDemo
{
    // The example creates a workbook, fills cells A1‑B2, sets a SUM formula in C1, calculates the workbook, and then calls GetPrecedents on the formula cell. It iterates the returned ReferredAreaCollection, builds readable addresses (handling external links and sheet names), writes each address to the console, and finally saves the workbook as an .xlsx file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path where the workbook will be saved
                string outputPath = "PrecedentsDemo.xlsx";

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate some sample data
                worksheet.Cells["A1"].PutValue(5);
                worksheet.Cells["A2"].PutValue(10);
                worksheet.Cells["B1"].PutValue(15);
                worksheet.Cells["B2"].PutValue(20);

                // Set a formula that references the range A1:B2
                Cell formulaCell = worksheet.Cells["C1"];
                formulaCell.Formula = "=SUM(A1:B2)";

                // Calculate formulas so that the workbook has up‑to‑date values
                workbook.CalculateFormula();

                // Retrieve the precedents (cells/ranges that the formula depends on)
                ReferredAreaCollection precedents = formulaCell.GetPrecedents();

                if (precedents != null && precedents.Count > 0)
                {
                    Console.WriteLine($"Precedents for cell {formulaCell.Name}:");
                    foreach (ReferredArea area in precedents)
                    {
                        // Build a human‑readable address string
                        StringBuilder addressBuilder = new StringBuilder();

                        if (area.IsExternalLink)
                        {
                            addressBuilder.Append("[");
                            addressBuilder.Append(area.ExternalFileName);
                            addressBuilder.Append("]");
                        }

                        // Sheet name (if empty, default to the current sheet)
                        string sheetName = string.IsNullOrEmpty(area.SheetName) ? worksheet.Name : area.SheetName;
                        addressBuilder.Append(sheetName);
                        addressBuilder.Append("!");

                        // Start cell
                        addressBuilder.Append(CellsHelper.CellIndexToName(area.StartRow, area.StartColumn));

                        // If the area spans more than one cell, add the end cell
                        if (area.IsArea)
                        {
                            addressBuilder.Append(":");
                            addressBuilder.Append(CellsHelper.CellIndexToName(area.EndRow, area.EndColumn));
                        }

                        Console.WriteLine($"  {addressBuilder}");
                    }
                }
                else
                {
                    Console.WriteLine($"No precedents found for cell {formulaCell.Name}.");
                }

                // Save the workbook so the user can inspect it if desired
                workbook.Save(outputPath, SaveFormat.Xlsx);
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

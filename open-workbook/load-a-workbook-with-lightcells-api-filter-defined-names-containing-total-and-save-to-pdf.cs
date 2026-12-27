using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace LightCellsDefinedNameFilter
{
    // Custom LightCells data provider used for saving the workbook.
    // This implementation tells the engine to process all sheets, rows and cells
    // without modifying any cell values.
    public class CustomLightCellsDataProvider : LightCellsDataProvider
    {
        // Indicates whether string values should be gathered.
        public bool IsGatherString()
        {
            return true;
        }

        // Return -1 to indicate that all rows should be processed.
        public int NextRow()
        {
            return -1; // Process all rows.
        }

        // Return -1 to indicate that all cells in a row should be processed.
        public int NextCell()
        {
            return -1; // Process all cells.
        }

        // Called when a new sheet is about to be processed.
        // Return true to process the sheet, false to skip it.
        public bool StartSheet(int sheetIndex)
        {
            return true; // Process every sheet.
        }

        // Called when a new row is about to be processed.
        public void StartRow(Row row)
        {
            // No custom row handling required.
        }

        // Called when a new cell is about to be processed.
        public void StartCell(Cell cell)
        {
            // No custom cell handling required.
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            const string inputFile = "input.xlsx";
            const string outputPdf = "filtered_output.pdf";

            try
            {
                // Verify that the input file exists to avoid FileNotFoundException.
                if (!File.Exists(inputFile))
                {
                    Console.WriteLine($"Input file '{inputFile}' not found.");
                    return;
                }

                // -----------------------------------------------------------------
                // 1. Load the workbook.
                // -----------------------------------------------------------------
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx);
                Workbook workbook = new Workbook(inputFile, loadOptions);
                Console.WriteLine($"Workbook '{inputFile}' loaded successfully.");

                // -----------------------------------------------------------------
                // 2. Filter defined names – keep only those that contain "Total".
                // -----------------------------------------------------------------
                void FilterNames(NameCollection names)
                {
                    var namesToRemove = new List<string>();
                    foreach (Name name in names)
                    {
                        if (!name.Text.Contains("Total", StringComparison.OrdinalIgnoreCase))
                        {
                            namesToRemove.Add(name.Text);
                        }
                    }

                    foreach (string nameText in namesToRemove)
                    {
                        names.Remove(nameText);
                        Console.WriteLine($"Removed defined name: {nameText}");
                    }
                }

                // Process workbook‑level defined names (global names).
                FilterNames(workbook.Worksheets.Names);

                // -----------------------------------------------------------------
                // 3. Save the filtered workbook as PDF.
                // -----------------------------------------------------------------
                var pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true,
                    Compliance = PdfCompliance.PdfA1b
                };

                workbook.Save(outputPdf, pdfOptions);
                Console.WriteLine($"Filtered workbook saved as PDF to '{outputPdf}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
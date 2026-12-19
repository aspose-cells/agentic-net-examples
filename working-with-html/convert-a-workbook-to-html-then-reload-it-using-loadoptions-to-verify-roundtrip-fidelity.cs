// Title: Save an Excel workbook as HTML with gridlines and Base64 images, then reload it using LoadOptions to validate round‑trip cell values and formulas (Aspose.Cells for .NET)
// Common Searches: Aspose.Cells C# save workbook to HTML with gridlines and load it back to compare cell values | how to ensure formulas are preserved when converting Excel to HTML using Aspose.Cells | load HTML file into an Aspose.Cells workbook with LoadOptions and verify round‑trip fidelity | C# example for exporting Excel to HTML and re‑importing with LoadFormat.Html in Aspose.Cells | Aspose.Cells round‑trip test between Excel and HTML in .NET
// Tags: HtmlSaveOptions export gridlines | HtmlSaveOptions embed images as base64 | LoadOptions LoadFormat.Html workbook import | round‑trip fidelity verification Aspose.Cells | compare cell formulas after HTML conversion | C# Aspose.Cells HTML round‑trip

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsHtmlRoundTrip
{
    // The sample creates a workbook with data and formulas, calculates the formulas, and saves it to HTML using HtmlSaveOptions (gridlines enabled, images embedded as Base64). It then loads the HTML back into a new workbook via LoadOptions with LoadFormat.Html, compares string values and formulas of key cells, and reports whether the round‑trip fidelity check passed.
    class Program
    {
        static void Main(string[] args)
        {
            // Define file names
            string htmlPath = "SampleWorkbook.html";

            // Step 1: Create a sample workbook with data and a formula
            Workbook originalWorkbook = new Workbook();
            Worksheet sheet = originalWorkbook.Worksheets[0];
            Cells cells = sheet.Cells;

            cells["A1"].PutValue("Item");
            cells["B1"].PutValue("Quantity");
            cells["C1"].PutValue("Price");
            cells["A2"].PutValue("Apple");
            cells["B2"].PutValue(10);
            cells["C2"].PutValue(0.5);
            cells["A3"].PutValue("Banana");
            cells["B3"].PutValue(5);
            cells["C3"].PutValue(0.3);
            // Total price per row
            cells["D2"].Formula = "=B2*C2";
            cells["D3"].Formula = "=B3*C3";
            // Grand total
            cells["D4"].Formula = "=SUM(D2:D3)";

            // Calculate formulas before saving
            originalWorkbook.CalculateFormula();

            // Save the workbook as HTML using HtmlSaveOptions
            HtmlSaveOptions htmlSaveOptions = new HtmlSaveOptions
            {
                ExportGridLines = true,
                ExportImagesAsBase64 = true,
                ExportActiveWorksheetOnly = false
                // SaveFormat is read‑only for HtmlSaveOptions; no need to set it
            };

            try
            {
                originalWorkbook.Save(htmlPath, htmlSaveOptions);
                Console.WriteLine($"Workbook saved to HTML: {htmlPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving HTML: {ex.Message}");
                return;
            }

            // Verify that the HTML file was created before attempting to load it
            if (!File.Exists(htmlPath))
            {
                Console.WriteLine($"HTML file not found: {htmlPath}");
                return;
            }

            // Step 2: Load the HTML back into a new workbook using LoadOptions
            LoadOptions loadOptions = new LoadOptions(LoadFormat.Html);
            Workbook loadedWorkbook;
            try
            {
                loadedWorkbook = new Workbook(htmlPath, loadOptions);
                Console.WriteLine("HTML loaded back into a workbook successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading HTML: {ex.Message}");
                return;
            }

            // Step 3: Verify round‑trip fidelity by comparing cell values and formulas
            Worksheet loadedSheet = loadedWorkbook.Worksheets[0];
            Cells loadedCells = loadedSheet.Cells;

            bool fidelityPassed = true;

            // Helper local function to compare cell values and formulas
            bool CompareCell(string address)
            {
                var originalCell = cells[address];
                var loadedCell = loadedCells[address];

                // Compare string representations of values
                string originalValue = originalCell.StringValue;
                string loadedValue = loadedCell.StringValue;

                if (originalValue != loadedValue)
                {
                    Console.WriteLine($"Value mismatch at {address}: Original='{originalValue}' Loaded='{loadedValue}'");
                    return false;
                }

                // Compare formulas if present
                string originalFormula = originalCell.Formula;
                string loadedFormula = loadedCell.Formula;

                if (!string.IsNullOrEmpty(originalFormula) || !string.IsNullOrEmpty(loadedFormula))
                {
                    if (originalFormula != loadedFormula)
                    {
                        Console.WriteLine($"Formula mismatch at {address}: Original='{originalFormula}' Loaded='{loadedFormula}'");
                        return false;
                    }
                }

                return true;
            }

            // List of cells to verify (including data and formula cells)
            string[] cellsToCheck = { "A1", "B1", "C1", "A2", "B2", "C2", "D2", "A3", "B3", "C3", "D3", "D4" };

            foreach (string addr in cellsToCheck)
            {
                if (!CompareCell(addr))
                {
                    fidelityPassed = false;
                }
            }

            // Output final result
            if (fidelityPassed)
            {
                Console.WriteLine("Round‑trip fidelity verification PASSED. All checked cells match.");
            }
            else
            {
                Console.WriteLine("Round‑trip fidelity verification FAILED. See mismatches above.");
            }

            // Optional: clean up generated files (uncomment if desired)
            // File.Delete(htmlPath);
        }
    }
}

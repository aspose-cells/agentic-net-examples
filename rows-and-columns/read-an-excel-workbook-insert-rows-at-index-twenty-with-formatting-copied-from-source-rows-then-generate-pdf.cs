// Title: C# Aspose.Cells: Insert rows at index 20 with source row formatting and export workbook to PDF
// Common Searches: how to insert multiple rows at a specific index and copy formatting using Aspose.Cells in C# | Aspose.Cells C# example for inserting rows at row 21 while preserving style | export modified Excel workbook to PDF after inserting rows with Aspose.Cells .NET | copy row style to newly inserted rows in Aspose.Cells and save as PDF | command line tool for inserting rows and converting Excel to PDF with Aspose.Cells
// Tags: Aspose.Cells insert rows with formatting | Aspose.Cells replicate row formatting C# | Aspose.Cells PDF export after row insertion | C# insert rows at specific index Aspose.Cells | command line Excel to PDF conversion Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsRowInsertAndPdf
{
    // The sample loads an Excel workbook using Aspose.Cells for .NET, inserts a configurable number of rows at zero‑based index 20, copies the style from a user‑specified source row to each new row across all used columns, and then saves the updated workbook as a PDF with PdfSaveOptions. It includes command‑line argument handling, input validation, and basic error reporting.
    class Program
    {
        static void Main(string[] args)
        {
            // Expect at least input and output paths
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: AsposeCellsRowInsertAndPdf <inputExcelPath> <outputPdfPath> [sourceRowIndex] [rowsToInsert]");
                return;
            }

            string inputPath = args[0];
            string outputPdfPath = args[1];
            int sourceRowIndex = 0;
            int rowsToInsert = 5;

            // Optional arguments
            if (args.Length >= 3 && !int.TryParse(args[2], out sourceRowIndex))
            {
                Console.WriteLine("Invalid sourceRowIndex argument. It must be an integer.");
                return;
            }

            if (args.Length >= 4 && !int.TryParse(args[3], out rowsToInsert))
            {
                Console.WriteLine("Invalid rowsToInsert argument. It must be an integer.");
                return;
            }

            // Validate input file existence
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            // Ensure output directory exists
            try
            {
                string outputDir = Path.GetDirectoryName(outputPdfPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to prepare output directory: {ex.Message}");
                return;
            }

            try
            {
                // Load the workbook
                using (Workbook workbook = new Workbook(inputPath))
                {
                    Worksheet worksheet = workbook.Worksheets[0];

                    // Validate source row index
                    if (sourceRowIndex < 0 || sourceRowIndex > worksheet.Cells.MaxDataRow)
                    {
                        Console.WriteLine($"Warning: sourceRowIndex {sourceRowIndex} is outside the used range. Using row 0 as fallback.");
                        sourceRowIndex = 0;
                    }

                    // Row index where new rows will be inserted (zero‑based). 20 corresponds to Excel row 21.
                    int insertAtIndex = 20;

                    // Insert the rows
                    worksheet.Cells.InsertRows(insertAtIndex, rowsToInsert);
                    Console.WriteLine($"Inserted {rowsToInsert} row(s) at index {insertAtIndex}.");

                    // Copy formatting from the source row to each newly inserted row
                    int maxColumn = worksheet.Cells.MaxDataColumn;
                    for (int i = 0; i < rowsToInsert; i++)
                    {
                        int destRowIndex = insertAtIndex + i;
                        for (int col = 0; col <= maxColumn; col++)
                        {
                            try
                            {
                                // Get style from source cell and apply to destination cell
                                Style srcStyle = worksheet.Cells[sourceRowIndex, col].GetStyle();
                                worksheet.Cells[destRowIndex, col].SetStyle(srcStyle);
                            }
                            catch (Exception ex)
                            {
                                Console.WriteLine($"Failed to copy style for cell ({destRowIndex}, {col}): {ex.Message}");
                            }
                        }
                    }
                    Console.WriteLine($"Copied formatting from source row {sourceRowIndex} to the inserted rows.");

                    // Prepare PDF save options (customize as needed)
                    PdfSaveOptions pdfOptions = new PdfSaveOptions
                    {
                        // Example customizations can be added here
                        // Compliance = PdfCompliance.PdfA1b,
                        // OnePagePerSheet = false
                    };

                    // Save the workbook as PDF
                    workbook.Save(outputPdfPath, pdfOptions);
                    Console.WriteLine($"Workbook successfully saved as PDF to \"{outputPdfPath}\".");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}

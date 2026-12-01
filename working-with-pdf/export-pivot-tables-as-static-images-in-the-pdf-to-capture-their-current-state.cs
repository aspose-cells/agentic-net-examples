// Title: Export Excel Pivot Tables as Static PNG Images and Embed Them into a PDF with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells export pivot table as PNG and add to PDF | How to render an Excel pivot table to an image file using Aspose.Cells | Create a PDF containing static images of pivot tables with Aspose.Cells .NET | Aspose.Cells generate PDF from worksheet pictures in C# | Save pivot table screenshots to PDF using Aspose.Cells and temporary folder
// Tags: pivot table image rendering Aspose.Cells | export pivot table to PNG C# | embed worksheet picture into PDF Aspose.Cells | PdfSaveOptions OnePagePerSheet Aspose.Cells | temporary image folder management C# | refresh and calculate pivot data Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Rendering;

// The sample loads an Excel workbook, iterates through its worksheets to locate pivot tables, refreshes and calculates each pivot, sets the print area to the pivot range, renders the range to a PNG image with SheetRender, inserts the image into a new worksheet of a second workbook, and saves that workbook as a PDF using PdfSaveOptions (OnePagePerSheet). Temporary image files are stored in a temp folder and cleaned up after the PDF is created.
class Program
{
    static void Main(string[] args)
    {
        const string inputFile = "input.xlsx";
        const string outputPdf = "PivotTables.pdf";

        // Verify that the input workbook exists
        if (!File.Exists(inputFile))
        {
            Console.WriteLine($"Error: Input file \"{inputFile}\" not found.");
            return;
        }

        try
        {
            // Load the source workbook
            Workbook srcWorkbook = new Workbook(inputFile);

            // Workbook that will hold images for PDF export
            Workbook pdfWorkbook = new Workbook();
            pdfWorkbook.Worksheets.Clear();

            int imageCounter = 0;
            string tempFolder = Path.Combine(Path.GetTempPath(), "AsposePivotImages");
            Directory.CreateDirectory(tempFolder);

            foreach (Worksheet ws in srcWorkbook.Worksheets)
            {
                if (ws.PivotTables == null || ws.PivotTables.Count == 0)
                    continue;

                for (int i = 0; i < ws.PivotTables.Count; i++)
                {
                    try
                    {
                        PivotTable pt = ws.PivotTables[i];

                        // Refresh pivot data and recalculate
                        pt.RefreshData();
                        pt.CalculateData();

                        // Determine the pivot table range
                        CellArea area = pt.TableRange1;
                        string rangeAddress = CellsHelper.CellIndexToName(area.StartRow, area.StartColumn) + ":" +
                                              CellsHelper.CellIndexToName(area.EndRow, area.EndColumn);

                        // Set print area to the pivot range
                        ws.PageSetup.PrintArea = rangeAddress;

                        // Image rendering options (default format is PNG)
                        ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                        {
                            OnePagePerSheet = true
                        };

                        // Render worksheet (limited by print area) to an image file
                        SheetRender sr = new SheetRender(ws, imgOptions);
                        string imagePath = Path.Combine(tempFolder, $"pivot_{imageCounter}.png");
                        sr.ToImage(0, imagePath);
                        Console.WriteLine($"Pivot table rendered to image: {imagePath}");

                        // Add the image to a new sheet in the PDF workbook
                        Worksheet imgSheet = pdfWorkbook.Worksheets.Add($"Pivot_{imageCounter}");
                        imgSheet.Pictures.Add(0, 0, imagePath);

                        imageCounter++;
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Warning: Failed to process pivot table #{i} on sheet \"{ws.Name}\". {ex.Message}");
                    }
                }
            }

            if (imageCounter == 0)
            {
                Console.WriteLine("No pivot tables were found in the source workbook.");
                return;
            }

            // Save the workbook containing images as a PDF
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                OnePagePerSheet = true
            };
            pdfWorkbook.Save(outputPdf, pdfOptions);
            Console.WriteLine($"PDF with static pivot table images saved to \"{outputPdf}\".");

            // Clean up temporary images
            try
            {
                Directory.Delete(tempFolder, true);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Warning: Could not delete temporary folder. {ex.Message}");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}

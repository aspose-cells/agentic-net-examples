using System;
using System.Collections;
using System.Collections.Generic;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace PdfCrossStringDemo
{
    class Program
    {
        /// <summary>
        /// Demonstrates how to activate custom text placement coordinates for precise PDF layout control.
        /// </summary>
        static void Main(string[] args)
        {
            const string outputPdfPath = "CustomTextPlacement.pdf";

            try
            {
                // -----------------------------------------------------------------
                // 1. Create a sample workbook with some data that will be exported.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate cells with sample data
                sheet.Cells["A1"].PutValue("Header");
                sheet.Cells["A2"].PutValue("This is a long piece of text that will normally overflow the cell width.");
                sheet.Cells["A3"].PutValue(12345);
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["B2"].PutValue(987.65);
                sheet.Cells["B3"].PutValue(DateTime.Now);

                // Apply basic formatting
                Style headerStyle = workbook.CreateStyle();
                headerStyle.Font.IsBold = true;
                headerStyle.Font.Size = 14;

                // Use CreateRange to apply style to a range (A1:B1)
                sheet.Cells.CreateRange("A1:B1").SetStyle(headerStyle);

                // -----------------------------------------------------------------
                // 2. Configure PdfSaveOptions.
                // -----------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true,               // Render each sheet on a separate page
                    Compliance = PdfCompliance.PdfA1b     // PDF/A-1b compliance
                };

                // -----------------------------------------------------------------
                // 3. (Optional) Define custom text placement coordinates.
                //    The TextCrossStringCoordinates collection is accessed via reflection
                //    because it is not part of the public API.
                // -----------------------------------------------------------------
                var coordinatesProperty = typeof(PdfSaveOptions).GetProperty("TextCrossStringCoordinates");
                if (coordinatesProperty != null)
                {
                    // Expected type: IDictionary<string, PointF>
                    if (coordinatesProperty.GetValue(pdfOptions) is IDictionary dict)
                    {
                        dict["A2"] = new PointF(100f, 200f); // Place text from A2 at (100,200) points
                        dict["B2"] = new PointF(300f, 200f); // Place text from B2 at (300,200) points
                    }
                    else
                    {
                        Console.WriteLine("Warning: Unable to cast TextCrossStringCoordinates to IDictionary.");
                    }
                }
                else
                {
                    Console.WriteLine("Info: PdfSaveOptions does not expose TextCrossStringCoordinates in this version.");
                }

                // -----------------------------------------------------------------
                // 4. Save the workbook as PDF using the configured options.
                // -----------------------------------------------------------------
                workbook.Save(outputPdfPath, pdfOptions);

                Console.WriteLine($"PDF successfully saved to '{outputPdfPath}'.");
                Console.WriteLine("Custom text coordinates (if supported) were applied.");
            }
            catch (Exception ex)
            {
                // Output detailed error information – never hide failures.
                Console.Error.WriteLine("An error occurred while generating the PDF:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
                Environment.Exit(1);
            }
        }
    }
}
// Title: Generate MHTML from Aspose.Cells workbook with IsIECompatible false and verify Chrome-compatible rendering in C#
// Common Searches: C# Aspose.Cells save workbook as MHTML without IE conditional comments | how to disable IE compatibility when exporting Excel to MHTML using Aspose.Cells | check generated MHTML for IE specific markup in C# | Aspose.Cells HtmlSaveOptions IsIECompatible false example code | open saved MHTML file in Google Chrome from C# program
// Tags: Aspose.Cells MHTML export with HtmlSaveOptions | disable IE compatibility in Aspose.Cells HTML output | export Excel workbook to MHTML C# | validate MHTML content for IE conditional comments | view Aspose.Cells MHTML in Google Chrome

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsMhtmlTest
{
    // The sample creates a Workbook, fills a 5x3 table, and uses HtmlSaveOptions (SaveFormat.MHtml) with IsIECompatible set to false, ExportImagesAsBase64 enabled, and merged CSS. It saves the file as .mht, reads the content, and checks for IE conditional comments. If none are found, the MHTML is confirmed to render correctly in standard browsers such as Google Chrome. Optional code to launch Chrome is included but commented out.
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the generated MHTML file
            string outputPath = "TestOutput.mht";

            // ------------------------------------------------------------
            // 1. Create a workbook and populate it with sample data
            // ------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Fill a simple table (A1:C5)
            for (int row = 0; row < 5; row++)
            {
                for (int col = 0; col < 3; col++)
                {
                    sheet.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                }
            }

            // ------------------------------------------------------------
            // 2. Configure HTML (MHTML) save options
            // ------------------------------------------------------------
            // HtmlSaveOptions can be used for MHTML by specifying the format in the constructor
            HtmlSaveOptions saveOptions = new HtmlSaveOptions(SaveFormat.MHtml)
            {
                // Disable IE‑specific compatibility mode
                IsIECompatible = false,

                // Export images as Base64 to keep everything inside the MHTML package
                ExportImagesAsBase64 = true,

                // Optional: make the output more compact
                ExportWorksheetCSSSeparately = false
            };

            // ------------------------------------------------------------
            // 3. Save the workbook as MHTML
            // ------------------------------------------------------------
            try
            {
                workbook.Save(outputPath, saveOptions);
                Console.WriteLine($"MHTML file saved to: {Path.GetFullPath(outputPath)}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while saving MHTML: {ex.Message}");
                return;
            }

            // ------------------------------------------------------------
            // 4. Verify that the generated MHTML does NOT contain IE‑specific markup
            // ------------------------------------------------------------
            // Ensure the file exists before attempting to read it
            if (!File.Exists(outputPath))
            {
                Console.WriteLine("MHTML file was not created.");
                return;
            }

            string fileContent;
            try
            {
                fileContent = File.ReadAllText(outputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while reading MHTML file: {ex.Message}");
                return;
            }

            bool containsIeConditional = fileContent.IndexOf("<![if IE", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                         fileContent.IndexOf("<!--[if IE", StringComparison.OrdinalIgnoreCase) >= 0;

            if (containsIeConditional)
            {
                Console.WriteLine("FAILURE: IE‑specific conditional comments were found in the MHTML output.");
            }
            else
            {
                Console.WriteLine("SUCCESS: No IE‑specific conditional comments detected. The MHTML should render correctly in standard browsers like Google Chrome.");
            }

            // ------------------------------------------------------------
            // 5. (Optional) Launch Google Chrome to display the file for manual verification
            // ------------------------------------------------------------
            // Note: This step is optional and works only if Chrome is in the system PATH.
            // Uncomment the following lines if you want the program to open Chrome automatically.

            //try
            //{
            //    var chromePath = "chrome"; // assumes 'chrome' command works
            //    System.Diagnostics.Process.Start(chromePath, $"\"{Path.GetFullPath(outputPath)}\"");
            //}
            //catch (Exception ex)
            //{
            //    Console.WriteLine($"Could not launch Chrome automatically: {ex.Message}");
            //}

            Console.WriteLine("Press any key to exit...");
            Console.ReadKey();
        }
    }
}

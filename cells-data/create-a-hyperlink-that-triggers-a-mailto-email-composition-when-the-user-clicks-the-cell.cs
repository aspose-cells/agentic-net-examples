using System;
using System.IO;
using Aspose.Cells;

namespace MailtoHyperlinkDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Define the cell that will contain the clickable text
                const string targetCell = "A1";
                const string displayText = "Email Me";

                // Put display text into the cell
                worksheet.Cells[targetCell].PutValue(displayText);

                // Define the mailto hyperlink address
                string mailtoAddress = "mailto:someone@example.com";

                // Add the hyperlink to the cell (covers only the target cell)
                // Overload: Add(firstRow, firstColumn, totalRows, totalColumns, address)
                int hyperlinkIndex = worksheet.Hyperlinks.Add(0, 0, 1, 1, mailtoAddress);
                // Set optional screen tip
                worksheet.Hyperlinks[hyperlinkIndex].ScreenTip = "Compose email to someone@example.com";

                // Save the workbook to a file
                string outputPath = "MailtoHyperlink.xlsx";
                workbook.Save(outputPath);

                // Verify by reading back the hyperlink address (ensure the file exists)
                if (File.Exists(outputPath))
                {
                    Workbook loaded = new Workbook(outputPath);
                    Hyperlink[] links = loaded.Worksheets[0].Cells.CreateRange(targetCell).Hyperlinks;
                    if (links.Length > 0)
                    {
                        Console.WriteLine($"Hyperlink added to {targetCell}: {links[0].Address}");
                    }
                    else
                    {
                        Console.WriteLine("No hyperlink found in the target cell.");
                    }

                    Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                }
                else
                {
                    Console.WriteLine($"Failed to find the saved workbook at '{outputPath}'.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the mailto hyperlink:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
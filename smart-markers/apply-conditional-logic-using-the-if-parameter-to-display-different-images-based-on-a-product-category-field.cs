// Title: Insert product‑category specific pictures into Excel rows using Aspose.Cells conditional logic in C#
// Common Searches: C# Aspose.Cells add different picture for each row based on category column | How to map product categories to images and insert them into an Excel sheet with Aspose.Cells | Aspose.Cells conditional image insertion using a dictionary of category to file path in C# | Insert default picture when category mapping not found with Aspose.Cells | Add picture to a specific cell in Excel using Aspose.Cells ShapeCollection.AddPicture C#
// Tags: conditional image insertion Aspose.Cells C# | category based picture mapping Excel | insert picture into worksheet cell Aspose.Cells | default image fallback Aspose.Cells | dictionary driven image selection C#

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ConditionalImageDemo
{
    // The program loads an Excel workbook, reads the product category from a column, selects an image path from a case‑insensitive dictionary (or a default image), checks file existence, inserts the picture into the same cell using ShapeCollection.AddPicture with a TwoCellAnchor, and saves the updated workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust these if you place the files elsewhere.
            const string inputWorkbookPath = "Products.xlsx";
            const string outputWorkbookPath = "Products_WithImages.xlsx";

            // Mapping of category names to image file paths.
            // Ensure the image files exist in the same folder as the executable or provide full paths.
            var categoryImageMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                { "Electronics", "electronics.jpg" },
                { "Clothing",    "clothing.jpg" },
                { "Food",        "food.jpg" }
                // Add more mappings as required.
            };

            // Default image used when a category has no explicit mapping.
            const string defaultImagePath = "default.jpg";

            // Validate that the input workbook exists.
            if (!File.Exists(inputWorkbookPath))
            {
                Console.WriteLine($"Error: Input workbook \"{inputWorkbookPath}\" not found.");
                return;
            }

            // Validate that at least the default image exists – other images are checked per row.
            if (!File.Exists(defaultImagePath))
            {
                Console.WriteLine($"Error: Default image \"{defaultImagePath}\" not found.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputWorkbookPath);
                Worksheet sheet = workbook.Worksheets[0]; // Work with the first worksheet.
                Cells cells = sheet.Cells;

                // Assume the data starts at row 1 (zero‑based index) with headers in row 0:
                // Column A – Product Name, Column B – Category.
                int firstDataRow = 1; // Zero‑based index (row 2 in Excel UI).
                int categoryColumnIndex = 1; // Column B.

                // Determine the last used row.
                int lastRow = cells.MaxDataRow;

                // Get the shape collection for adding pictures.
                ShapeCollection shapes = sheet.Shapes;

                // Iterate through each data row.
                for (int row = firstDataRow; row <= lastRow; row++)
                {
                    // Read the category value.
                    string category = cells[row, categoryColumnIndex].StringValue?.Trim() ?? string.Empty;

                    // Decide which image to use.
                    string imagePath;
                    if (!string.IsNullOrEmpty(category) && categoryImageMap.TryGetValue(category, out string mappedPath))
                    {
                        imagePath = mappedPath;
                    }
                    else
                    {
                        imagePath = defaultImagePath;
                    }

                    // Verify that the selected image file exists.
                    if (!File.Exists(imagePath))
                    {
                        Console.WriteLine($"Warning: Image file \"{imagePath}\" not found for row {row + 1}. Skipping this row.");
                        continue;
                    }

                    // Add the picture anchored to the current row.
                    using (FileStream imageStream = new FileStream(imagePath, FileMode.Open, FileAccess.Read))
                    {
                        // AddPicture expects zero‑based indices.
                        // topRow = bottomRow = row, leftColumn = rightColumn = categoryColumnIndex.
                        Picture pic = shapes.AddPicture(row, categoryColumnIndex, row, categoryColumnIndex, imageStream);

                        // Set the anchor type so the picture moves and resizes with the cell.
                        pic.AnchorType = ShapeAnchorType.TwoCellAnchor;
                    }

                    Console.WriteLine($"Inserted image \"{Path.GetFileName(imagePath)}\" for category \"{category}\" at row {row + 1}.");
                }

                // Save the modified workbook.
                workbook.Save(outputWorkbookPath);
                Console.WriteLine($"Workbook saved successfully as \"{outputWorkbookPath}\".");
            }
            catch (Exception ex)
            {
                // Output full exception details for debugging.
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.ToString());
            }
        }
    }
}

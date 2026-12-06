// Title: How to add double‑line borders around the outer edges of a summary block (A1:D5) with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set double line border on the outer edge of a range | C# apply double borders only to perimeter cells in Excel using Aspose.Cells | How to style outer borders of a block with double line in Aspose.Cells .NET | Apply double line cell borders to a summary table (A1:D5) with Aspose.Cells | Using StyleFlag to apply only border settings in Aspose.Cells C#
// Tags: double line border formatting Aspose.Cells | outer edge border application C# | StyleFlag border-only usage Aspose.Cells | CellBorderType.Double example C# | Excel range perimeter styling Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using System.Drawing;

namespace SetDoubleLineBorders
{
    // The example creates a workbook, fills the range A1:D5 with sample data, defines a style with a double line border, and uses a StyleFlag to apply that border only to the outer perimeter cells of the range before saving the file as SummaryBlock_DoubleLineBorders.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Define the summary block range (A1:D5)
                int startRow = 0;   // Row index for A1
                int startCol = 0;   // Column index for A1
                int endRow = 4;     // Row index for row 5
                int endCol = 3;     // Column index for column D

                // Populate the block with sample data
                for (int r = startRow; r <= endRow; r++)
                {
                    for (int c = startCol; c <= endCol; c++)
                    {
                        cells[r, c].PutValue($"R{r + 1}C{c + 1}");
                    }
                }

                // Prepare a style that uses a double line border
                Style borderStyle = workbook.CreateStyle();
                borderStyle.Borders[BorderType.TopBorder].LineStyle = CellBorderType.Double;
                borderStyle.Borders[BorderType.BottomBorder].LineStyle = CellBorderType.Double;
                borderStyle.Borders[BorderType.LeftBorder].LineStyle = CellBorderType.Double;
                borderStyle.Borders[BorderType.RightBorder].LineStyle = CellBorderType.Double;

                // Optional: set border color (black) for clarity
                borderStyle.Borders[BorderType.TopBorder].Color = Color.Black;
                borderStyle.Borders[BorderType.BottomBorder].Color = Color.Black;
                borderStyle.Borders[BorderType.LeftBorder].Color = Color.Black;
                borderStyle.Borders[BorderType.RightBorder].Color = Color.Black;

                // Use a StyleFlag to apply only border settings
                StyleFlag flag = new StyleFlag();
                flag.Borders = true;

                // Apply the double line border only to the outer edges of the block
                for (int r = startRow; r <= endRow; r++)
                {
                    for (int c = startCol; c <= endCol; c++)
                    {
                        // Determine which borders belong to the outer edge for this cell
                        bool isTopEdge = r == startRow;
                        bool isBottomEdge = r == endRow;
                        bool isLeftEdge = c == startCol;
                        bool isRightEdge = c == endCol;

                        // Skip cells that are not on the outer perimeter
                        if (!isTopEdge && !isBottomEdge && !isLeftEdge && !isRightEdge)
                            continue;

                        // Clone the base style so we can clear unwanted borders per cell
                        Style cellStyle = workbook.CreateStyle();

                        // Apply only the necessary borders for this cell
                        if (isTopEdge)
                        {
                            cellStyle.Borders[BorderType.TopBorder].LineStyle = CellBorderType.Double;
                            cellStyle.Borders[BorderType.TopBorder].Color = Color.Black;
                        }
                        if (isBottomEdge)
                        {
                            cellStyle.Borders[BorderType.BottomBorder].LineStyle = CellBorderType.Double;
                            cellStyle.Borders[BorderType.BottomBorder].Color = Color.Black;
                        }
                        if (isLeftEdge)
                        {
                            cellStyle.Borders[BorderType.LeftBorder].LineStyle = CellBorderType.Double;
                            cellStyle.Borders[BorderType.LeftBorder].Color = Color.Black;
                        }
                        if (isRightEdge)
                        {
                            cellStyle.Borders[BorderType.RightBorder].LineStyle = CellBorderType.Double;
                            cellStyle.Borders[BorderType.RightBorder].Color = Color.Black;
                        }

                        // Apply the style to the current cell
                        cells[r, c].SetStyle(cellStyle, flag);
                    }
                }

                // Save the workbook
                string outputPath = "SummaryBlock_DoubleLineBorders.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while setting borders:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}

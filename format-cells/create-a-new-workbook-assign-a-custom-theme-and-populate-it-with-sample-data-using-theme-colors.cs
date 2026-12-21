// Title: C# example: create an Excel workbook, apply a custom theme, and style rows with theme colors using Aspose.Cells
// Common Searches: Aspose.Cells C# apply custom theme to new workbook and style header row | How to define and use a 12‑color custom theme in Aspose.Cells for .NET | C# code to populate Excel sheet with product data and calculate totals using Aspose.Cells | Set background and font colors from a custom theme for rows in Aspose.Cells | Auto‑fit columns and recalculate formulas after styling workbook with Aspose.Cells C#
// Tags: custom theme definition for XLSX workbook Aspose.Cells | apply theme colors to Excel header row Aspose.Cells | style data rows with Accent2 theme color Aspose.Cells | populate worksheet with product quantity price data Aspose.Cells | auto‑fit columns and recalculate formulas Aspose.Cells | C# workbook creation and theme application Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;

// The sample creates a new Workbook, defines a 12‑color custom theme named "MyCustomTheme", and applies it to the workbook. It adds product, quantity, price, and total rows, using formulas for totals. Header cells are styled with the Accent1 background and Text1 font from the theme, while data rows use Accent2 background and Text2 font. Columns are auto‑fitted, formulas are calculated, and the workbook is saved as CustomThemeDemo.xlsx.
class Program
{
    static void Main()
    {
        // Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet sheet = workbook.Worksheets[0];

        // Define a custom theme (12 colors required)
        Color[] customColors = new Color[]
        {
            Color.FromArgb(255, 255, 255), // Background1
            Color.FromArgb(0, 0, 0),       // Text1
            Color.FromArgb(242, 242, 242), // Background2
            Color.FromArgb(64, 64, 64),    // Text2
            Color.FromArgb(0, 112, 192),   // Accent1
            Color.FromArgb(255, 192, 0),   // Accent2
            Color.FromArgb(112, 173, 71),  // Accent3
            Color.FromArgb(255, 0, 0),     // Accent4
            Color.FromArgb(255, 0, 255),   // Accent5
            Color.FromArgb(0, 255, 255),   // Accent6
            Color.FromArgb(0, 0, 255),     // Hyperlink
            Color.FromArgb(128, 0, 128)    // Followed Hyperlink
        };

        // Apply the custom theme
        try
        {
            workbook.CustomTheme("MyCustomTheme", customColors);
        }
        catch (Exception ex)
        {
            Console.WriteLine("Failed to apply custom theme: " + ex.Message);
            return;
        }

        // Populate sample data
        Cells cells = sheet.Cells;
        cells["A1"].PutValue("Product");
        cells["B1"].PutValue("Quantity");
        cells["C1"].PutValue("Price");
        cells["D1"].PutValue("Total");

        string[] products = { "Apple", "Banana", "Cherry" };
        int[] quantities = { 10, 5, 12 };
        double[] prices = { 0.5, 0.3, 0.8 };

        for (int i = 0; i < products.Length; i++)
        {
            int row = i + 2; // Data starts at row 2
            cells[$"A{row}"].PutValue(products[i]);
            cells[$"B{row}"].PutValue(quantities[i]);
            cells[$"C{row}"].PutValue(prices[i]);
            cells[$"D{row}"].Formula = $"=B{row}*C{row}";
        }

        // Style the header row using theme colors (Accent1 background, Text1 font)
        Style headerStyle = workbook.CreateStyle();
        headerStyle.ForegroundThemeColor = new ThemeColor(ThemeColorType.Accent1, 0);
        headerStyle.Pattern = BackgroundType.Solid;
        headerStyle.Font.ThemeColor = new ThemeColor(ThemeColorType.Text1, 0);
        headerStyle.Font.IsBold = true;
        headerStyle.Font.Size = 12;

        for (int col = 0; col < 4; col++)
        {
            Cell headerCell = cells[0, col];
            headerCell.SetStyle(headerStyle);
        }

        // Style data rows using theme colors (Accent2 background, Text2 font)
        Style dataStyle = workbook.CreateStyle();
        dataStyle.ForegroundThemeColor = new ThemeColor(ThemeColorType.Accent2, 0);
        dataStyle.Pattern = BackgroundType.Solid;
        dataStyle.Font.ThemeColor = new ThemeColor(ThemeColorType.Text2, 0);
        dataStyle.Font.Size = 11;

        for (int row = 1; row <= products.Length; row++)
        {
            for (int col = 0; col < 4; col++)
            {
                Cell dataCell = cells[row, col];
                dataCell.SetStyle(dataStyle);
            }
        }

        // Auto‑fit columns and calculate formulas
        sheet.AutoFitColumns();
        workbook.CalculateFormula();

        // Save the workbook
        string outputPath = "CustomThemeDemo.xlsx";
        try
        {
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("Error saving workbook: " + ex.Message);
        }
    }
}

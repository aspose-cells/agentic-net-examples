using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeAdjustmentAudit
{
    class Program
    {
        // Path to the audit log file
        private const string LogFilePath = "ShapeAdjustmentsLog.txt";

        static void Main(string[] args)
        {
            try
            {
                // Ensure the log file is clean for each run
                File.WriteAllText(LogFilePath,
                    $"Shape Adjustment Audit Log - {DateTime.Now:yyyy-MM-dd HH:mm:ss}{Environment.NewLine}{Environment.NewLine}");

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Add an auto shape (Chevron) to the worksheet
                // Parameters: type, upper left row, upper left column, upper left offset X, upper left offset Y, width, height
                Shape shape = worksheet.Shapes.AddAutoShape(AutoShapeType.Chevron, 5, 5, 0, 0, 200, 100);
                shape.Name = "AuditChevron";

                LogMessage(
                    $"Added shape '{shape.Name}' of type '{shape.AutoShapeType}' at position (Row:{shape.UpperLeftRow}, Column:{shape.UpperLeftColumn})");

                // Access the geometry of the shape
                Geometry geometry = shape.Geometry;

                // Ensure there is at least one adjust guide; if not, add a custom one for demonstration
                if (geometry.ShapeAdjustValues.Count == 0)
                {
                    // Add a custom guide named \"Roundness\" with an initial value
                    geometry.ShapeAdjustValues.Add("Roundness", 0.2);
                    LogMessage($"Added custom adjust guide 'Roundness' with initial value 0.2");
                }

                // Log initial adjust values
                int guideIndex = 0;
                foreach (ShapeGuide guide in geometry.ShapeAdjustValues)
                {
                    LogMessage($"Initial adjust value - Guide index: {guideIndex}, Value: {guide.Value}");
                    guideIndex++;
                }

                // Simulate adjustments: modify each guide value and log the change
                guideIndex = 0;
                foreach (ShapeGuide guide in geometry.ShapeAdjustValues)
                {
                    double oldValue = guide.Value;
                    double newValue = GetAdjustedValue(oldValue);
                    guide.Value = newValue;
                    LogAdjustmentChange(shape.Name, $"Guide{guideIndex}", oldValue, newValue);
                    guideIndex++;
                }

                // Save the workbook to demonstrate that changes persist
                string outputFile = "ShapeAdjustmentAuditDemo.xlsx";
                workbook.Save(outputFile);
                LogMessage($"Workbook saved as '{outputFile}'");

                Console.WriteLine("Shape adjustment audit completed. See the log file for details.");
            }
            catch (Exception ex)
            {
                LogMessage($"Error: {ex.Message}");
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }

        /// <summary>
        /// Calculates a new value for demonstration purposes.
        /// </summary>
        private static double GetAdjustedValue(double current)
        {
            // Simple logic: increase by 0.1 but keep within 0.0 - 1.0 range
            double adjusted = current + 0.1;
            if (adjusted > 1.0) adjusted = 1.0;
            return adjusted;
        }

        /// <summary>
        /// Writes a generic message to the audit log with a timestamp.
        /// </summary>
        private static void LogMessage(string message)
        {
            string line = $"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] {message}";
            File.AppendAllText(LogFilePath, line + Environment.NewLine);
        }

        /// <summary>
        /// Logs a specific shape adjustment change.
        /// </summary>
        private static void LogAdjustmentChange(string shapeName, string guideName, double oldValue, double newValue)
        {
            string message = $"Shape '{shapeName}' - Guide '{guideName}' changed from {oldValue} to {newValue}";
            LogMessage(message);
        }
    }
}
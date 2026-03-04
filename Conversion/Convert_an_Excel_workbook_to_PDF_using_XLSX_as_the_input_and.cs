using System;
using Aspose.Cells;

namespace AsposeCellsExamples
{
    public class ConvertExcelToPdfDemo
    {
        public static void Main(string[] args)
        {
            // Path to the source XLSX file
            string sourcePath = "input.xlsx";

            // Path where the resulting PDF will be saved
            string destPath = "output.pdf";

            // Load the workbook
            Workbook workbook = new Workbook(sourcePath);

            // Save the workbook as PDF
            workbook.Save(destPath, SaveFormat.Pdf);

            Console.WriteLine("Conversion completed successfully.");
        }
    }
}
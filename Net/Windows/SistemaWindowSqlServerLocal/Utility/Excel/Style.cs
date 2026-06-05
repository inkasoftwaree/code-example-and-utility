using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Spreadsheet;

namespace Office.Utility.Excel
{
    public static class ExcelStyle
    {

        public static Stylesheet VocStyleSheet()
        {
            Stylesheet styleSheet = new Stylesheet();

            NumberingFormats nfs = new NumberingFormats();
            uint iExcelIndex = 164;
            NumberingFormat nf2decimal = new NumberingFormat();
            nf2decimal.NumberFormatId = UInt32Value.FromUInt32(iExcelIndex++);
            nf2decimal.FormatCode = StringValue.FromString("#,##0.00");
            nfs.Append(nf2decimal);

            NumberingFormat nf1decimal = new NumberingFormat();
            nf1decimal.NumberFormatId = UInt32Value.FromUInt32(iExcelIndex++);
            nf1decimal.FormatCode = StringValue.FromString("#,##0.0");
            nfs.Append(nf1decimal);

            nfs.Count = (uint)nfs.ChildElements.Count;

            Fonts fonts = new Fonts();
            // 0 - normal fonts 

            DocumentFormat.OpenXml.Spreadsheet.Font myFont = new DocumentFormat.OpenXml.Spreadsheet.Font()
            {
                FontSize = new FontSize() { Val = 11 },
                Color = new DocumentFormat.OpenXml.Spreadsheet.Color() { Rgb = new HexBinaryValue() { Value = "000000" } },
                FontName = new FontName() { Val = "Calibri" }
            };
            fonts.Append(myFont);

            //1 - font bold
            myFont = new DocumentFormat.OpenXml.Spreadsheet.Font()
            {
                Bold = new Bold(),
                FontSize = new FontSize() { Val = 11 },
                Color = new DocumentFormat.OpenXml.Spreadsheet.Color() { Rgb = new HexBinaryValue() { Value = "000000" } },
                FontName = new FontName() { Val = "Calibri" }
            };
            fonts.Append(myFont);

            //2 - font title
            myFont = new DocumentFormat.OpenXml.Spreadsheet.Font()
            {
                Bold = new Bold(),
                FontSize = new FontSize() { Val = 20 },
                Color = new DocumentFormat.OpenXml.Spreadsheet.Color() { Rgb = new HexBinaryValue() { Value = "000000" } },
                FontName = new FontName() { Val = "Verdana" }
            };
            fonts.Append(myFont);

            //3 - font bold - Montos
            myFont = new DocumentFormat.OpenXml.Spreadsheet.Font()
            {
                Bold = new Bold(),
                FontSize = new FontSize() { Val = 12 },
                Color = new DocumentFormat.OpenXml.Spreadsheet.Color() { Rgb = new HexBinaryValue() { Value = "000000" } },
                FontName = new FontName() { Val = "Calibri" }
            };
            fonts.Append(myFont);


            Fills fills = new Fills();

            //0 - default fill
            Fill fill = new Fill()
            {
                PatternFill = new PatternFill() { PatternType = PatternValues.None }
            };
            fills.Append(fill);

            //1 - default fill - subtitulo            
            fill = new Fill()
            {
                PatternFill = new PatternFill()
                {
                    PatternType = PatternValues.None
                    //ForegroundColor = new ForegroundColor() { Rgb = "FFFFEB9C" },
                    //ForegroundColor = new ForegroundColor() {Theme=5,Tint= 0.39997558519241921 },
                    //BackgroundColor = new BackgroundColor() { Theme = 8, Tint = 0.59996337778862885 }
                }
            };
            //PatternFill patternFill = new PatternFill() { PatternType = PatternValues.Solid };
            //patternFill.ForegroundColor= new ForegroundColor() { Rgb = HexBinaryValue.FromString("00ff9728") };
            //patternFill.BackgroundColor = new BackgroundColor() { Rgb = patternFill.ForegroundColor.Rgb };        
            //fill.Append(patternFill);
            fills.Append(fill);

            fills.Count = UInt32Value.FromUInt32((uint)fills.ChildElements.Count);

            Borders borders = new Borders();

            //normal borders
            Border border = new Border()
            {

                LeftBorder = new LeftBorder(),
                RightBorder = new RightBorder(),
                TopBorder = new TopBorder(),
                BottomBorder = new BottomBorder(),
                DiagonalBorder = new DiagonalBorder()
            };
            borders.Append(border);

            //borders applied
            border = new Border()
            {
                LeftBorder = new LeftBorder() { Color = new DocumentFormat.OpenXml.Spreadsheet.Color() { Auto = true }, Style = BorderStyleValues.Thin },
                RightBorder = new RightBorder() { Color = new DocumentFormat.OpenXml.Spreadsheet.Color() { Auto = true }, Style = BorderStyleValues.Thin },
                TopBorder = new TopBorder() { Color = new DocumentFormat.OpenXml.Spreadsheet.Color() { Auto = true }, Style = BorderStyleValues.Thin },
                BottomBorder = new BottomBorder() { Color = new DocumentFormat.OpenXml.Spreadsheet.Color() { Auto = true }, Style = BorderStyleValues.Thin },
                DiagonalBorder = new DiagonalBorder()
            };
            borders.Append(border);

            CellFormats cellFormats = new CellFormats();

            //0- normal texto
            CellFormat cellFormat = new CellFormat()
            {
                FormatId = 0,
                FontId = 0,
                FillId = 0U,
                BorderId = 1U,
                ApplyFill = true,
                Alignment = new Alignment() { Vertical = VerticalAlignmentValues.Top }
            };
            cellFormats.Append(cellFormat);

            //1 - subtitle
            cellFormat = new CellFormat()
            {
                FormatId = 1,
                FontId = 1,
                FillId = 0U,
                BorderId = 1,
                //Alignment = new Alignment() { WrapText = true },
                ApplyFill = true,
                Alignment = new Alignment() { Vertical = VerticalAlignmentValues.Top }
            };
            cellFormats.Append(cellFormat);

            //2 - subtitle table
            cellFormat = new CellFormat()
            {
                FormatId = 2,
                FontId = 1,
                FillId = 0U,
                BorderId = 1,
                Alignment = new Alignment() { Horizontal = HorizontalAlignmentValues.Center, Vertical = VerticalAlignmentValues.Center },
                //Alignment = new Alignment() { WrapText = true },
                ApplyFill = true,

            };
            cellFormats.Append(cellFormat);

            //3 -title
            cellFormat = new CellFormat()
            {
                FormatId = 3,
                FontId = 2,
                FillId = 0U,
                BorderId = 1,
                Alignment = new Alignment() { Horizontal = HorizontalAlignmentValues.Center, Vertical = VerticalAlignmentValues.Center },
                ApplyFill = true
            };
            cellFormats.Append(cellFormat);



            //4 - montos
            cellFormat = new CellFormat()
            {
                FormatId = 4,
                FontId = 3,
                FillId = 0U,
                BorderId = 1,
                Alignment = new Alignment() { Horizontal = HorizontalAlignmentValues.Center, Vertical = VerticalAlignmentValues.Center },
                ApplyFill = true
            };
            cellFormats.Append(cellFormat);



            //5- normal texto centrado
            cellFormat = new CellFormat()
            {
                FormatId = 5,
                FontId = 0,
                FillId = 0U,
                BorderId = 1,
                Alignment = new Alignment() { Horizontal = HorizontalAlignmentValues.Center, Vertical = VerticalAlignmentValues.Center },
                ApplyFill = true
            };
            cellFormats.Append(cellFormat);

            //6- normal numero dos decimales
            cellFormat = new CellFormat()
            {
                FormatId = 6,
                FontId = 0,
                FillId = 0U,
                BorderId = 1,
                ApplyFill = true,
                NumberFormatId = nf2decimal.NumberFormatId,
                ApplyNumberFormat = BooleanValue.FromBoolean(true),
                Alignment = new Alignment() { Vertical = VerticalAlignmentValues.Top }
            };
            cellFormats.AppendChild(cellFormat);

            //7- normal texto ultimo
            cellFormat = new CellFormat()
            {
                FormatId = 7,
                FontId = 0,
                FillId = 0U,
                BorderId = 1U,
                ApplyFill = true,
                Alignment = new Alignment() { WrapText = false, Vertical = VerticalAlignmentValues.Top }
            };
            cellFormats.Append(cellFormat);


            //8- firmas
            cellFormat = new CellFormat()
            {
                FormatId = 5,
                FontId = 0,
                FillId = 0U,
                BorderId = 1,
                Alignment = new Alignment() { Horizontal = HorizontalAlignmentValues.Center, Vertical = VerticalAlignmentValues.Bottom },
                ApplyFill = true
            };
            cellFormats.Append(cellFormat);

            styleSheet.Append(nfs);
            styleSheet.Append(fonts);
            styleSheet.Append(fills);
            styleSheet.Append(borders);
            styleSheet.Append(cellFormats);

            return styleSheet;
        }

    }
}

Date
Region
Product
SalesAmount
Quantity


let
    Source = Excel.Workbook(File.Contents("C:\SalesData.xlsx"), null, true),
    Sales_Table = Source{[Item="Sheet1",Kind="Sheet"]}[Data],
    PromotedHeaders = Table.PromoteHeaders(Sales_Table),
    ChangedType = Table.TransformColumnTypes(
        PromotedHeaders,
        {
            {"Date", type date},
            {"Region", type text},
            {"Product", type text},
            {"SalesAmount", type number},
            {"Quantity", Int64.Type}
        }
    )
in
    ChangedType

Total Sales = SUM(Sales[SalesAmount])

Total Quantity = SUM(Sales[Quantity])

Average Sales = AVERAGE(Sales[SalesAmount])

Monthly Sales =
CALCULATE(
    [Total Sales],
    MONTH(Sales[Date])
)

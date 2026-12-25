# Sales file checker

Finds errors in an Excel or CSV sales file before anyone builds a report on it, and lists the exact rows to fix.

**Built with:** Python · pandas · openpyxl

## Why

A public practice dataset of Adidas US sales (9,648 rows) shows total sales of about $900 million. One command shows why that shouldn't be trusted:

```
$ python check_sales_file.py adidas.xlsx --price "Price per Unit" --qty "Units Sold" --total "Total Sales"

Total is off by a fixed factor: 'Total Sales' is 10 times price x quantity.
3,886 rows (40%). These rows hold 96% of the reported total.
```

If price and units are right, the real figure is about $120 million. A dashboard built straight on the file would look fine and be wrong.

## What it checks

| Check | Example |
|---|---|
| Duplicate rows | The same order pasted twice |
| Missing values | A product name left empty |
| Numbers stored as text | `₹1,200` typed as text, which Excel won't add |
| Inconsistent names | `Delhi` and `delhi ` counted as two cities |
| Total off by a fixed factor | Total is exactly 10, 100 or 1,000 times price × quantity |
| Total doesn't match | Total isn't price × quantity for another reason |

## Try it

```bash
pip install -r requirements.txt
python check_sales_file.py examples/small_shop_orders.csv --price Price --qty Qty --total Total
```

The example file is made up, with one error of each main type. The tool writes [`small_shop_orders_check.xlsx`](examples/small_shop_orders_check.xlsx) with a summary and the rows to check. It never changes your file.

Leave out `--price`, `--qty` and `--total` to run only the general checks.

## Limits

- It finds problems and doesn't fix them. Someone who knows the business has to decide which number is right.
- A total that doesn't match may be a real discount or tax.
- It reads the first sheet only and expects headers in the first row.

## Tests

`pytest` checks that every planted error is found on the right row, and that a clean file reports nothing.

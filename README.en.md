# Compare two Excel price lists by SKU

The [sample report](examples/preview.png) shows two price increases, two decreases, two unchanged items, one addition and one removal. Two more SKUs need a decision before their prices can be compared. All sample products and prices are fictional.

| SKU | What the report found | What to check |
|---|---|---|
| 00101 | The kettle rose from ₽1,250.50 to ₽1,310.50, up 4.80%. | Check whether the ₽60 increase was agreed. |
| 00109 | The same tea strainer appears twice in the new list at ₽245 and ₽260. | Check rows 9 and 11. Do the prices refer to different warehouses or pack sizes? |
| 00110 | The new price is available on request. | Ask for a numeric quote. The tool leaves the change unresolved. |

## Run the sample locally

Download the [project archive](https://github.com/gochaboy1/price-diff-local/archive/refs/heads/main.zip), unzip it and open a terminal in the folder containing `price_diff.py`. Use Python 3.10 or newer.

```sh
python -m pip install -r requirements.txt
python price_diff.py examples/old.xlsx examples/new.xlsx result.html
```

Open `result.html` in your browser. Use a new output filename for each run. The report and validation messages are in Russian. Prices are shown in rubles. The tool does no currency conversion.

## Check your own files

Use two `.xlsx` files, older list first. On the first worksheet, put `SKU`, `Name` and `Price` in cells A1 through C1. Keep SKUs as text to preserve leading zeros. Matching is case-sensitive. Copy formula results as values before running the comparison. A price like `1250.50` or `1250,50` works.

If your supplier uses a different layout, [request a format review](https://github.com/gochaboy1/price-diff-local/issues/new?template=format-en.md). Include column names, two fictional rows and the result you expect. The discussion is public. Keep real files, customer information and payment details private.

Custom adaptations for a single standard layout start at ₽1,500. Asking for an estimate creates no obligation.

This project was developed with AI assistance. [Русская версия](README.md)

# Print Order XLSX Receipt

A print manager can upload the synthetic order sheet and receive links in the original rows. The order in row 2 is Atlas and the order in row 4 is Map. Each receipt link reports pending, then serves that order’s PDF.

[Run and verify the demo](#run-and-verify-the-demo)

## Run and verify the demo

Verified on Linux with CPython 3.12.3, pip 24.0, and setuptools 80.9.0. To try it manually, run `print-order-xlsx-receipt "$PROJECT/examples/orders.xlsx" receipt.xlsx`. Once the address is printed, open the workbook and follow a receipt link. POST an empty body to `http://127.0.0.1:8080/process` to complete the queue, then reload the receipt. Press Ctrl+C to stop. The build interpreter needs setuptools 68 or newer.

Start in the checkout root in Bash. Install a wheel into a temporary environment and run the demo from outside the checkout.

```bash
PROJECT="$(pwd)"
RUN_DIR="$(mktemp -d)"
python3.12 -m pip wheel --no-build-isolation --no-deps --wheel-dir "$RUN_DIR" .
python3.12 -m venv "$RUN_DIR/venv"
. "$RUN_DIR/venv/bin/activate"
python -m pip install --no-index --no-deps "$RUN_DIR"/*.whl
cd "$RUN_DIR"
```

```bash
python "$PROJECT/tests/test_cli.py"
```

## Engineering decision

The worksheet row coordinate is preserved before assigning a receipt address. Compressing the input rows would move Map’s link into the blank row. A stable route serves status and then the document from the same job.

See the [implementation](src/print_order_xlsx_receipt.py) and the [regression tests](tests/test_cli.py).

## Run the tests

Run the full suite from the same temporary directory with its environment active.

```bash
python -m unittest discover -s "$PROJECT/tests" -v
```

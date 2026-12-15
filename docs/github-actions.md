# Review workbook changes in a pull request

This workflow runs `xlreview` on every `.xlsx` or `.xlsm` file a pull request changes, writes
the report to the job summary and fails the job when it finds a risk.

```yaml
name: workbook review

on:
  pull_request:
    paths: ["**/*.xlsx", "**/*.xlsm"]

jobs:
  xlreview:
    runs-on: ubuntu-latest
    steps:
      - uses: actions/checkout@v4
        with:
          fetch-depth: 0
      - uses: actions/setup-python@v5
        with:
          python-version: "3.12"
      - run: pip install git+https://github.com/victorbarrera1/xlreview
      - name: Review changed workbooks
        shell: bash
        run: |
          base="${{ github.event.pull_request.base.sha }}"
          status=0
          while IFS= read -r file; do
            old=/dev/null
            if git cat-file -e "$base:$file" 2>/dev/null; then
              old="$RUNNER_TEMP/old.xlsx"
              git show "$base:$file" > "$old"
            fi
            new="$file"
            [ -f "$new" ] || new=/dev/null
            echo "### $file" >> "$GITHUB_STEP_SUMMARY"
            xlreview diff "$old" "$new" --format markdown >> "$GITHUB_STEP_SUMMARY" || status=1
          done < <(git diff --name-only "$base" HEAD -- '*.xlsx' '*.xlsm')
          exit $status
```

Use `--fail-on warning` to be stricter, or `--fail-on never` to only report.

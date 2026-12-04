# Ex Squared

Ex Squared turns a selected expense section in an Obsidian note into a formatted Excel summary.

## Export expenses

1. In a Markdown note, select from the `Budget for Period` heading through the last expense bullet in the period.
2. Run **Export selected expenses to Excel** from the Command palette, or right-click the selection and choose the same command.
3. The plugin saves a date-stamped `.xlsx` file in the vault's `Exports` folder and inserts a link to it after the selected section. If that filename already exists, it adds a number to avoid overwriting the earlier file.

The workbook groups expenses by card. Each card has a section header with its total, followed by payment-source subtotals. The first hashtag on each expense bullet identifies the payment source; the second identifies the card. Day-level parenthetical totals and other day-level tags are ignored.

## Example

In Obsidian, expenses are nested under dated day bullets. Each expense starts with a payment-source tag, a card tag, and an amount. Select from **Budget for Period** through the last expense bullet before exporting.

<img src="assets/example-budget.gif" alt="Selecting the budget heading through the final expense bullet in Obsidian" width="360">

The exported Excel workbook groups those expenses by card and shows a subtotal for each payment source:

![Example Excel summary showing card totals and payment-source subtotals](assets/example-budget-expense-summary.png)

Use this Markdown template to format an expense section:

```markdown
***Budget for Period: $0.00***
- 01/01 monday #example-day-tag
  - #example-source #example-card $0.00 sample expense
```

The plugin processes notes locally and does not transmit note contents.

## License

Ex Squared is licensed under GPL-3.0-only. The production bundle includes fflate, which is licensed under MIT; its license notice is included in the generated `main.js` file.

## Development

- `npm install` installs dependencies.
- `npm run dev` watches and bundles the plugin.
- `npm run build` type-checks and creates the production bundle.

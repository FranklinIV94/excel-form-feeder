# Excel Form Feeder - User Guide

## Setup Instructions

### Step 1: Enable Macros
When you open the workbook, Excel will show a security warning. Click **Enable Content** or **Enable Macros** to activate the buttons.

### Step 2: Understand the Structure
- **Data Entry Tab** — This is where you enter all information
- **Document Tabs** — These auto-populate from Data Entry
- **Buttons** — Generate Documents / Clear All Fields

### Step 3: Enter Your Data
Fill in all highlighted (gold/brown) cells on the Data Entry tab. These are the input fields.

### Step 4: Review Documents
Click through each document tab to verify the data pulled correctly.

### Step 5: Generate PDFs
Click the **Generate Documents** button. PDFs will be saved to:
```
C:\Generated Documents\[Account Name] - [Date]\
```

### Step 6: Reset for Next Account
Click **Clear All Fields** to reset the form.

---

## Customization Guide

### Adding New Fields

1. Add the input cell on the Data Entry tab
2. On document tabs, reference it with: `='Data Entry'!CellReference`
3. Update ClearAllFields macro to include the new cell

### Adding New Document Tabs

1. Create your document template as a new tab
2. Link cells to Data Entry using references
3. Add the tab name to the `tabs` array in GeneratePDFs

### Changing Output Location

Edit this line in Module1:
```vba
outputBase = "C:\Your\Custom\Path\"
```

---

## Troubleshooting

| Issue | Solution |
|-------|----------|
| Buttons don't work | Enable macros |
| PDFs not saving | Check folder permissions |
| #REF! errors | Don't delete/rearrange structure |
| File saved as .xlsx | Macros lost — use .xlsm |

## Contact

For customization or support:
- Franklin J Bryant IV
- (561) 479-8624
- franklin@simplifyingbusinesses.com

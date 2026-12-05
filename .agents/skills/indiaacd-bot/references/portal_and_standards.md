# III India Academy Portal DOM, Schema & Validation Reference

## Portal Endpoints
- Base URL: `https://iiiindia.in` (`INDIAACD_BASE_URL`)
- Login Page: `https://iiiindia.in/login/index.php`
  - Inputs: `#username`, `#password`, `#loginbtn`
- Dashboard Page: `https://iiiindia.in/my`
  - Candidate greeting: top bar text `| Hi <CANDIDATE NAME>`
  - Logout button: `LOGOUT` link/button on navbar and bottom banner

## Course Overview & III Timer DOM Patterns
```html
<span class="categoryname text-truncate">
    <b> Required hours: 75</b>
    <p class="dashhourclass">
        <b>Time Spent Hours: 110 Hours 1 Min</b><br>
        <b>Due Date: 22 Jan 2027</b>
    </p>
</span>
```
- **Refresh button:** `<a class="btn btn-warning" href="https://iiiindia.in/my"> REFRESH TIMER </a>`
- **III Timer fallback text:** `You have already spent : 110 Hours and 1 Minutes`

### Parsing Rules
- `Required hours`: `r"Required\s*hours\s*:\s*(\d+(?:\.\d+)?)"` -> `int(round(float(val) * 60))` minutes
- `Time Spent`: `r"Time\s*Spent\s*Hours\s*:\s*(?:(\d+)\s*Hours?)?\s*(?:and\s*)?(?:(\d+)\s*Min(?:ute)?s?)?"`
- `III Timer` fallback: `r"already\s*spent\s*:\s*(?:(\d+)\s*Hours?)?\s*(?:and\s*)?(?:(\d+)\s*Min(?:ute)?s?)?"`
- `Due Date`: `r"Due\s*Date\s*:\s*([^<\n\r]+)"`

## `UserInput.xlsx` Schema
- Sheets: `Sheet1`, `Archive`
- Columns (exact order):
  `Username`, `Password`, `Status`, `Exception`, `Candidate Name`, `Time Spent`, `Required Hours`, `Due Date`, `Last Updated`, `Progress (%)`
- Always filter out blank `Username` rows before counting, processing, or rendering HTML.

## Validation Commands
```powershell
.\indiaacd_env\Scripts\python.exe -m compileall -q main.py build.py subtasks tests
.\indiaacd_env\Scripts\ruff.exe check .
.\indiaacd_env\Scripts\python.exe -m unittest discover -s tests -v
.\indiaacd_env\Scripts\python.exe build.py
```

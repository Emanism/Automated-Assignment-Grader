# Automated Assignment Grader for Google Classroom

This Google Apps Script automates the process of importing assignments and grades from Google Classroom into a central Google Sheet for efficient tracking and reporting. The script handles multiple courses (bootcamps/cohorts), supports fuzzy name matching, and writes assignment grades directly to the relevant student rows and assignment columns, adding new columns as new assignments appear.

---

## Features

- **Bulk Grading Update:** Loops through all bootcamps/courses listed in a `Config` tab and updates grades for each.
- **Google Classroom Integration:** Pulls coursework and grades via the Google Classroom API.
- **Automatic Column Management:** Adds new assignment columns to the sheet automatically when new coursework is found.
- **Fuzzy Name Matching:** Handles variations in student names using Levenshtein distance to align Classroom users with sheet entries.
- **Comprehensive Status Logging:** Logs progress and potential mismatches for easy debugging.
- **Flexible Execution:** Supports updating all courses at once, or running focused updates for a single bootcamp/cohort.

---

## How It Works

1. **Configuration:**  
   - A Google Sheet with a `Config` tab lists all bootcamps/courses to process.
   - Each student roster tab should have student names in column B (starting from row 2).

2. **Execution:**  
   - For each course/tab listed in `Config`, the script:
     - Fetches all assignments from Google Classroom.
     - Matches each Classroom user to a student in the sheet using fuzzy matching.
     - Writes the assigned/numeric grade, or a `1` for "TURNED_IN", or `0` if not submitted.
     - Adds new columns for new assignments as needed.

3. **Name Matching:**  
   - Uses Levenshtein distance to match Classroom full names to the closest student name in the sheet (with a threshold).

---

## Setup

### Prerequisites

- Google Workspace account with access to Google Classroom and Google Sheets.
- Enable [Google Classroom Advanced Service](https://developers.google.com/apps-script/advanced/classroom) in your Apps Script project.

### Sheet Structure

- **Config Tab:**  
  Columns: Bootcamp | X | Course ID | Sheet Tab  
  (Course ID and Tab name are required for each row.)
- **Student Tabs:**  
  - Student names must be in column B, starting from row 2.
  - Each assignment will have a column (added automatically if missing).

### Script Configuration

Replace these with your own IDs in the script:

```javascript
var ss     = SpreadsheetApp.openById('<YOUR_SHEET_ID>');
```

Update the wrappers for your bootcamps as needed.

---

## Usage

1. Copy and paste the script into your Google Apps Script editor.
2. Update the spreadsheet ID and wrappers for your use case.
3. **To update all grades:**  
   Run `updateAllGrades()`.
4. **To update a single bootcamp:**  
   Use one of the provided wrapper functions (e.g., `updateDS13()`), or run `updateSingleBootcamp(courseId, sheetName)` directly.

---

## Customization

- **Add or remove bootcamps** in the `Config` tab to control which courses are updated.
- **Adjust fuzzy matching threshold** (currently 0.5) in `findBestMatch` if you need stricter or looser matching.
- **Modify wrapper functions** to support your own bootcamp/course codes and sheet names.

---

## Error Handling & Logging

- The script logs missing sheets, missing students, and assignment column additions.
- Rows in `Config` missing course IDs or tab names are skipped.
- If a student's name can't be matched with sufficient confidence, the script logs a warning and skips that grade.

---

## Example

```javascript
function updateAllGrades() {
  // Loops each row in Config, runs updateGradesForCourse for each
}
```

---

## License

MIT License

---

## Author

- Shahzadi Eman
- shahzadieman1122@gmail.com

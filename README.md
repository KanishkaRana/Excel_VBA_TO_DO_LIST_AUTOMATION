# Excel_VBA_TO_DO_LIST_AUTOMATION


A simple interactive **To-Do List built in Microsoft Excel using VBA and Conditional Formatting**.

## 📌 Project Overview

This project is a basic Excel automation tool that allows users to mark tasks as completed or incomplete using a **Done button**.

The project combines:

* Microsoft Excel
* VBA / Macros
* Conditional Formatting
* Basic cell referencing
* Simple automation logic

## ⚙️ How It Works

Each task has a status value:

| Value | Display         |
| ----- | --------------- |
| `1`   | ✓ Completed     |
| `0`   | ✕ Not Completed |

Conditional Formatting is used to display the appropriate symbol based on the status value.

The VBA macro toggles the selected task between `1` and `0` whenever the **Done** button is clicked.

### Example

```text
0 → 1 → 0 → 1
```

So:

**First click:** ✕ → ✓

**Second click:** ✓ → ✕

## 🛠️ VBA Logic

The macro identifies the selected task and updates its corresponding status cell.

The VBA is intentionally kept minimal, while Conditional Formatting handles the visual representation of the task status.

## 🎯 Purpose

I built this project to practice **Excel VBA automation** and understand how VBA can interact with Excel cells and user actions.

Rather than using VBA for all the formatting, I used VBA to control the underlying value and allowed Excel's Conditional Formatting to handle the visual output.

## 📂 Files

* `ToDoList(excel).xlsm` — Excel workbook containing the To-Do List and VBA macro

## 💡 Key Learning

This small project helped me understand how:

**User Action → VBA → Cell Value → Conditional Formatting → Visual Output**

can work together to create an interactive Excel tool.

## 🚀 Future Improvements

Possible improvements include:

* Add new tasks directly through VBA
* Add due dates and priorities
* Add a task completion percentage
* Add a progress bar
* Add a button to clear completed tasks
* Improve the overall UI/UX

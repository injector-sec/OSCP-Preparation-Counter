# OSCP Preparation Timer ⚡

A modern, minimalistic digital countdown timer specifically designed for OSCP (Offensive Security Certified Professional) study sessions with automatic Excel logging.

## ✨ Features

- **Digital Clock Display**: Clean digital timer with static display (no distractions)
- **Subtle Dark Theme**: Black background, easy on the eyes during long study sessions
- **Multiple Durations**: Select from 15 minutes to 5 hours
- **Excel Logging**: Automatically logs sessions to a beautifully formatted Excel spreadsheet
- **Forced Logging**: Cannot close without logging (or leaving blank)
- **Session Tracking**: Records date, day, From/To times with seconds, and total duration
- **Visual Status Indicators**: Color-coded status (Ready, Running, Paused, Complete)
- **Responsive Design**: Fully resizable window with centered timer display

## 🎨 Design

- **Subtle Dark Theme**: Professional black interface (#0a0a0a, #1a1a1a)
- **Digital Clock Style**: Large monospace digits (58pt Consolas)
- **Color-Coded Timer**:
  - Classic Green (#00ff00) when ready/running
  - Red (#ff0000) when paused or stopped
- **No Distractions**: Static colons (no blinking animation)
- **Flat Design**: Modern flat buttons with subtle colors
- **Visual Status**: Color-coded indicators for current state

## 📊 Excel Log Format

Sessions are saved to `OSCP_Learning_Log.xlsx` with the following columns:

| Date | Day | From | To | Duration | Activities & Learnings |
|------|-----|------|----|---------|-----------------------|
| 2025-02-27 | Thursday | 02:30:15 PM | 03:30:45 PM | 1h 0m 30s | Completed Buffer Overflow exercises |

**Features:**
- Professional formatted headers (blue background, white text)
- **From** column: Session start time with seconds
- **To** column: Session end time with seconds  
- **Duration** column: Total time in hours, minutes, and seconds
- Alternating row colors for readability
- Auto-sized columns
- Wrapped text in Activities column
- Frozen header row
- Borders around all cells

## 📦 Requirements

- Python 3.x
- tkinter (usually comes pre-installed with Python)
- openpyxl (for Excel file handling)

## 🚀 Installation

1. **Install Python dependencies:**
   ```bash
   pip install openpyxl
   ```
   
2. **Verify tkinter** (usually pre-installed):
   - **Ubuntu/Debian**: `sudo apt-get install python3-tk`
   - **Fedora**: `sudo dnf install python3-tkinter`
   - **macOS/Windows**: Included with Python

## 💻 Usage

1. **Run the application:**
   ```bash
   python3 oscp_timer.py
   ```

2. **Select Duration**: Choose your study session length from the dropdown menu (default: 1 Hour)

3. **Control Timer**:
   - Click **▶ START** to begin countdown
   - Click **⏸ PAUSE** to pause the timer
   - Click **▶ RESUME** to continue
   - Click **↻ RESET** to restart (only when paused)

4. **End Session**:
   - Wait for timer to complete, OR
   - Click the ✕ button, OR
   - Press **ESC** key

5. **Log Your Work**:
   - A dialog appears asking for your accomplishments
   - Shows "From" time, "To" time, and total duration
   - Enter your activities, achievements, and learnings
   - Press **Ctrl+Enter** or click **💾 SAVE & CLOSE**
   - Leave blank to skip logging (won't be saved)

## ⏱️ Time Options

- 15 Minutes
- 30 Minutes  
- 45 Minutes
- 1 Hour
- 1.5 Hours
- 2 Hours
- 3 Hours
- 4 Hours
- 5 Hours

## ⌨️ Keyboard Shortcuts

- **ESC**: Close application (prompts for log)
- **Ctrl+Enter** (in log dialog): Save and close

## 💡 Tips

- Timer stays centered when you resize the window
- Timer color changes: Green (ready/running), Red (paused/stopped)
- Status indicator shows current state (Ready/Running/Paused/Complete)
- Excel file is created automatically on first use
- Each session is logged with precise timestamps including seconds
- Duration is calculated automatically
- Leave log entry blank if you don't want to record that session
- The Excel file can be opened anytime to review your progress

## 🎯 Study Recommendations

- Use 1-2 hour focused sessions with breaks
- Document specific topics, exercises, or machines completed
- Note any challenges faced and how you solved them
- Track your weak areas for targeted review
- Review your log weekly to identify patterns and progress

## 🎨 Color Scheme

Subtle Dark Theme:
- **Background Dark**: #0a0a0a (near black)
- **Background Medium**: #1a1a1a (dark gray)
- **Accent Border**: #2a2a2a (subtle gray)
- **Text Green**: #00ff00 (classic green for running state)
- **Text Red**: #ff0000 (red for paused/stopped)
- **Text Gray**: #666666 (labels and hints)
- **Text White**: #cccccc (general text)

## 📸 Features Showcase

- ⏱️ Digital clock with static display (no distractions)
- 📊 Professional Excel logging with From/To/Duration
- 🎯 Precise session tracking with seconds
- 📝 Detailed activity logging
- 🔄 Pause/Resume functionality
- ↻ Quick reset option
- 💾 Auto-save to spreadsheet
- 🚫 Single close dialog (no repeat prompts)

## 🤝 Support

If you encounter any issues:
1. Ensure Python 3.x is installed
2. Install openpyxl: `pip install openpyxl`
3. Verify tkinter is available
4. Check write permissions in the script directory

## 📄 License

Free to use for your OSCP preparation journey. Good luck with your certification! 🔐🎓

---

**Pro Tip**: Keep the Excel log updated and review it regularly. It's a great way to track your progress and identify areas that need more focus! 💪

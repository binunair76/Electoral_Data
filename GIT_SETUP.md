# Git Setup Guide for Excel Data Grouping Project

## Current Project Status
✅ **Project files ready for version control**
✅ **`.gitignore` file created**
⚠️ **Git installation required**

## Steps to Add Project to Git

### Step 1: Install Git (if not already installed)
1. Download Git from: https://git-scm.com/download/windows
2. Install with default settings
3. Restart VS Code after installation

### Step 2: Initialize Git Repository
Open terminal in VS Code and run:
```bash
git init
```

### Step 3: Configure Git (first time only)
```bash
git config --global user.name "Your Name"
git config --global user.email "your.email@example.com"
```

### Step 4: Add Project Files
```bash
git add .
git commit -m "Initial commit: Excel Data Grouping Program

- Excel file processing with multiple sheets
- Data grouping by ward number (###/### pattern)
- Border styling after each group
- Multi-sheet output with preserved structure"
```

### Step 5: Connect to Remote Repository (Optional)
To push to GitHub, GitLab, or other remote:
```bash
git remote add origin <repository-url>
git branch -M main
git push -u origin main
```

## Project Files Included
- `excel_grouper.py` - Main program
- `requirements.txt` - Python dependencies
- `README.md` - Documentation
- `.github/copilot-instructions.md` - Project context
- `.gitignore` - Git ignore rules
- `.vscode/tasks.json` - VS Code tasks

## Git Ignore Configuration
The `.gitignore` file excludes:
- Python cache files (`__pycache__/`, `*.pyc`)
- Virtual environments
- IDE settings
- Excel output files (`*.xlsx`)
- Logs and temporary files

## VS Code Git Integration
Once Git is installed, you can use VS Code's built-in Git features:
- Source Control panel (Ctrl+Shift+G)
- Stage changes
- Commit messages
- Push/pull operations
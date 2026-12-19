# Cricket Auction System

This project contains a Streamlit-based cricket auction system for managing player bidding, team budgets, captain assignments, and exportable auction data.

## What the app does

- Uploads a PowerPoint presentation containing player details
- Parses player names, player types, and player images from slides
- Creates and initializes auction teams with a starting budget
- Pre-assigns captains and vice-captains before the auction begins
- Sells players to teams while enforcing budget and squad rules
- Searches for players during the auction
- Rolls back the last auction or a specific player sale
- Exports player and team data to Excel files
- Switches to a captains display view for presenting team leadership

## Requirements

Install Python 3.10 or later. From the project root, create and activate a virtual environment, then install the dependencies.

### macOS and Linux

```bash
python3 -m venv .venv
source .venv/bin/activate
python -m pip install --upgrade pip
pip install -r cricket_auction/requirements.txt
```

### Windows (PowerShell)

```powershell
py -m venv .venv
.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
pip install -r cricket_auction/requirements.txt
```

If PowerShell prevents environment activation, use Command Prompt instead:

```bat
.venv\Scripts\activate.bat
```

## Run the app

With the virtual environment activated, run from the project root:

```bash
streamlit run cricket_auction/auction_app.py
```

When finished, you can leave the virtual environment by running `deactivate`.

## Usage guide

1. Start the app and open the browser URL shown by Streamlit.
2. Upload a PowerPoint (`.pptx`) file with one player per slide.
3. Each player slide should include:
   - A player name as text
   - A player type as text, such as `Batsman`, `Bowler`, or `All Rounder`
   - A player image (optional)
4. Configure the number of teams, team names, and initial budget.
5. Initialize the teams.
6. Pre-assign captain and vice-captain roles if needed.
7. Use the auction screen to sell players to teams.
8. Use the rollback section to undo a transaction if needed.
9. Export Excel reports from the app when needed.

## PowerPoint slide parsing

- The app recognizes `BATSMAN`, `BOWLER`, `ALL ROUNDER`, `ALL-ROUNDER`, `BATTING ALL-ROUNDER`, and `BOWLING ALL-ROUNDER` labels. Player types are stored in normalized form (`BATSMAN`, `BOWLER`, or `ALL ROUNDER`).
- Player name and type may be in separate text boxes on the same slide.
- A slide is loaded as a player only when both a name and a recognized player type are found. Slides without a recognized type, such as a cover slide, are skipped.
- Player images are taken from the first image found on the slide when present.

## Notes

- Include player type information in the slide text so the app can identify the player's category.
- The auction logic checks team budgets and tracks the remaining slots needed to complete an 11-player squad.
- The captains display page is useful for showcasing team leadership in a presentation-style format.

# Cricket Auction App

This project contains a Streamlit-based cricket auction system for managing player bidding, team budgets, captain assignments, and exportable auction data.

## What the app does

The application lets you:

- Upload a PowerPoint presentation containing player details
- Parse player names, player types, and player images from each slide
- Create and initialize auction teams with a starting budget
- Pre-assign captains and vice-captains before the auction begins
- Sell players to teams while enforcing budget and squad rules
- Search for players quickly during the auction
- Roll back the last auction or a specific player sale
- Export player and team data to Excel files
- Switch to a captains display view for presenting team leadership

## Requirements

Make sure you have Python installed, then install the dependencies:

```bash
pip install streamlit python-pptx pillow pandas openpyxl
```

## Run the app

From the project root, run:

```bash
streamlit run cricket_auction/auction_app.py
```

## Usage guide

1. Start the app and open the browser URL shown by Streamlit.
2. Upload a PowerPoint file with one player per slide.
3. Each slide should include:
   - player name text
   - player type text such as Batsman, Bowler, or All Rounder
   - a player image
4. Configure the number of teams, team names, and initial budget.
5. Initialize the teams.
6. Pre-assign captain and vice-captain roles if needed.
7. Use the auction screen to sell players to teams.
8. Use the rollback section if you need to undo a transaction.
9. Export Excel reports from the sidebar when needed.

## Notes

- The app expects player type information to be present in the slide text so it can identify the player category.
- The auction logic checks team budgets and keeps track of the remaining slots needed to complete a squad of 11 players.
- The captains display page is useful for showcasing team leadership in a presentation-style format.

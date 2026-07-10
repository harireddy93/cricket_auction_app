import streamlit as st
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from PIL import Image
import io
import json
from datetime import datetime
import pandas as pd
from io import BytesIO

# Page configuration
st.set_page_config(
    page_title="Cricket Auction System",
    page_icon="🏏",
    layout="wide"
)

# Initialize session state
if 'players' not in st.session_state:
    st.session_state.players = []
if 'teams' not in st.session_state:
    st.session_state.teams = {}
if 'auction_history' not in st.session_state:
    st.session_state.auction_history = []
if 'current_player_index' not in st.session_state:
    st.session_state.current_player_index = 0
if 'search_mode' not in st.session_state:
    st.session_state.search_mode = False
if 'searched_player' not in st.session_state:
    st.session_state.searched_player = None
if 'search_results' not in st.session_state:
    st.session_state.search_results = []
if 'selected_search_index' not in st.session_state:
    st.session_state.selected_search_index = 0
if 'pre_assigned_roles' not in st.session_state:
    st.session_state.pre_assigned_roles = {}  # {team_name: {'captain': player_name, 'vice_captain': player_name}}
if 'show_captains_page' not in st.session_state:
    st.session_state.show_captains_page = False

def extract_image_from_shape(shape):
    """Extract image from PowerPoint shape and return as bytes"""
    try:
        if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
            image = shape.image
            image_bytes = image.blob
            # Return the raw bytes instead of PIL Image to avoid reference issues
            return image_bytes
    except Exception as e:
        # Silent fail for non-image shapes
        pass
    return None

def bytes_to_image(image_bytes):
    """Convert image bytes to PIL Image without EXIF auto-rotation"""
    if image_bytes:
        try:
            img = Image.open(io.BytesIO(image_bytes))
            # Disable EXIF-based auto-rotation by PIL
            # This prevents unwanted rotation of images
            img.load()
            return img
        except Exception as e:
            return None
    return None

def parse_ppt(ppt_file):
    """Parse PowerPoint file and extract player information"""
    players = []
    player_types = ['BATSMAN', 'BOWLER', 'ALL ROUNDER', 'ALLROUNDER']  # Define player types
    
    try:
        prs = Presentation(ppt_file)
        
        for slide_num, slide in enumerate(prs.slides):
            player_data = {
                'name': '',
                'type': '',
                'image_bytes': None,  # Store as bytes
                'team': 'Unsold',
                'price': 0,
                'slide_number': slide_num + 1
            }
            
            text_items = []
            image_bytes_list = []
            
            # First pass: collect all text and images separately
            for shape in slide.shapes:
                # Extract text
                if hasattr(shape, "text") and shape.text.strip():
                    text = shape.text.strip()
                    text_items.append(text)
                
                # Extract image as bytes
                img_bytes = extract_image_from_shape(shape)
                if img_bytes:
                    image_bytes_list.append(img_bytes)
            
            # Process text items to separate name and type
            extracted_name = ''
            extracted_type = ''
            
            for text in text_items:
                text_upper = text.upper().strip()
                
                # Check if this text contains a player type
                found_type = False
                for ptype in player_types:
                    if ptype in text_upper:
                        # Extract the player type
                        extracted_type = ptype.replace('ALLROUNDER', 'ALL ROUNDER')  # Normalize
                        
                        # Remove the player type from text to get the name (case-insensitive)
                        import re
                        extracted_name = re.sub(re.escape(ptype), '', text_upper, flags=re.IGNORECASE).strip()
                        # Restore original case for name if possible
                        if extracted_name:
                            # Find the actual case-insensitive match and remove it
                            for i in range(len(text)):
                                if text_upper[i:i+len(ptype)] == ptype:
                                    extracted_name = (text[:i] + text[i+len(ptype):]).strip()
                                    break
                        
                        found_type = True
                        break
                
                # If no type found and we don't have a name yet, use this as name
                if not found_type and not extracted_name:
                    extracted_name = text
            
            player_data['name'] = extracted_name
            player_data['type'] = extracted_type
            
            # Assign the first image found (stored as bytes)
            if image_bytes_list:
                player_data['image_bytes'] = image_bytes_list[0]
            
            # Only add if we have at least a name
            if player_data['name']:
                players.append(player_data)
                # Debug info
                img_size = len(player_data['image_bytes']) if player_data['image_bytes'] else 0
                st.write(f"Slide {slide_num + 1}: {player_data['name']} ({player_data['type']}) - Image: {img_size} bytes")
    
    except Exception as e:
        st.error(f"Error parsing PPT: {e}")
    
    return players

def initialize_teams():
    """Initialize teams with budget"""
    team_names = st.session_state.get('team_names', [])
    initial_budget = st.session_state.get('initial_budget', 100)
    old_teams = st.session_state.get('teams', {})
    
    teams = {}
    old_team_names = set(old_teams.keys())
    new_team_names = set(team_names)
    
    for team in team_names:
        if team in old_teams:
            # Team name already exists, preserve its data
            teams[team] = old_teams[team]
        else:
            # New team, create with default values
            teams[team] = {
                'budget': initial_budget,
                'players': [],
                'spent': 0,
                'captain': None,
                'vice_captain': None
            }
    
    return teams

def sell_player(player_index, team_name, price):
    """Sell player to a team"""
    if team_name and price > 0:
        player = st.session_state.players[player_index]
        
        # Check if player is already sold to a different team
        if player['team'] != 'Unsold' and player['team'] != team_name:
            st.error(f"❌ {player['name']} is already sold to {player['team']}! Cannot sell to multiple teams.")
            return False
        
        # Check if team already has 11 players (including captain and vice-captain)
        if len(st.session_state.teams[team_name]['players']) >= 11:
            st.error(f"❌ {team_name} already has 11 players! Cannot add more.")
            return False
        
        # Check if team has enough budget for current purchase
        if st.session_state.teams[team_name]['budget'] < price:
            st.error(f"❌ {team_name} doesn't have enough budget! Need ₹{price}L but has ₹{st.session_state.teams[team_name]['budget']}L")
            return False
        
        # Check if team will have enough budget to fill remaining slots with minimum 50L per player
        # Note: Captain and Vice-Captain count as 2 of the 11 players
        # Use effective team status which includes pre-assigned roles
        team_status = get_team_status(st.session_state.teams[team_name])
        current_total = team_status['total']  # This includes pre-assigned captain/vice-captain
        players_after_sale = current_total + 1
        players_needed = 11 - players_after_sale
        budget_after_sale = st.session_state.teams[team_name]['budget'] - price
        minimum_budget_required = players_needed * 50  # Minimum 50L per remaining player slot
        
        if players_needed > 0 and budget_after_sale < minimum_budget_required:
            st.error(f"❌ Cannot sell this player to {team_name}!\n\n"
                    f"After this purchase:\n"
                    f"• Players: {players_after_sale}/11 (needs {players_needed} more)\n"
                    f"• Budget left: ₹{budget_after_sale}L\n"
                    f"• Minimum required: ₹{minimum_budget_required}L (₹50L × {players_needed} players)\n\n"
                    f"Shortfall: ₹{minimum_budget_required - budget_after_sale}L")
            return False
        
        # If player is being transferred from another team, remove from old team
        old_team = player['team']
        if old_team != 'Unsold' and old_team in st.session_state.teams:
            # Remove player from old team
            st.session_state.teams[old_team]['players'] = [
                p for p in st.session_state.teams[old_team]['players'] 
                if p['name'] != player['name']
            ]
            # Refund the old price
            st.session_state.teams[old_team]['budget'] += player['price']
            st.session_state.teams[old_team]['spent'] -= player['price']
        
        # Determine role based on pre-assignment
        player_role = 'Player'
        if team_name in st.session_state.pre_assigned_roles:
            if st.session_state.pre_assigned_roles[team_name].get('captain') == player['name']:
                player_role = 'Captain'
            elif st.session_state.pre_assigned_roles[team_name].get('vice_captain') == player['name']:
                player_role = 'Vice-Captain'
        
        # Save to history for rollback
        st.session_state.auction_history.append({
            'player_index': player_index,
            'old_team': old_team,
            'old_price': player['price'],
            'new_team': team_name,
            'new_price': price,
            'timestamp': datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        })
        
        # Update player
        player['team'] = team_name
        player['price'] = price
        
        # Update team
        st.session_state.teams[team_name]['budget'] -= price
        st.session_state.teams[team_name]['spent'] += price
        st.session_state.teams[team_name]['players'].append({
            'name': player['name'],
            'type': player['type'],
            'price': price,
            'role': player_role  # Assign pre-determined role
        })
        
        return True
    return False

def rollback_last_auction():
    """Rollback the last auction transaction"""
    if st.session_state.auction_history:
        last_action = st.session_state.auction_history.pop()
        player_index = last_action['player_index']
        
        player = st.session_state.players[player_index]
        new_team = last_action['new_team']
        new_price = last_action['new_price']
        
        # Restore player state
        player['team'] = last_action['old_team']
        player['price'] = last_action['old_price']
        
        # Restore team budget
        st.session_state.teams[new_team]['budget'] += new_price
        st.session_state.teams[new_team]['spent'] -= new_price
        st.session_state.teams[new_team]['players'].remove(player['name'])
        
        st.success(f"✅ Rolled back: {player['name']} from {new_team}")
        return True
    else:
        st.warning("⚠️ No actions to rollback!")
        return False

def rollback_player_auction(player_index):
    """Rollback auction for a specific player"""
    player = st.session_state.players[player_index]
    
    if player['team'] != 'Unsold' and player['price'] > 0:
        old_team = player['team']
        old_price = player['price']
        
        # Restore player state
        player['team'] = 'Unsold'
        player['price'] = 0
        
        # Restore team budget - FIXED
        if old_team in st.session_state.teams:
            st.session_state.teams[old_team]['budget'] += old_price
            st.session_state.teams[old_team]['spent'] -= old_price
            # Remove player from team's player list
            st.session_state.teams[old_team]['players'] = [
                p for p in st.session_state.teams[old_team]['players'] 
                if p['name'] != player['name']
            ]
        
        # Remove from auction history if exists
        st.session_state.auction_history = [
            action for action in st.session_state.auction_history 
            if not (action['player_index'] == player_index and action['new_team'] == old_team)
        ]
        
        st.success(f"✅ Rolled back: {player['name']} from {old_team} (₹{old_price}L refunded)")
        return True
    else:
        st.warning(f"⚠️ {player['name']} has not been sold yet!")
        return False

def update_player_role(team_name, player_name, new_role):
    """Update player role (Captain/Vice-Captain/Player)"""
    if team_name in st.session_state.teams:
        team = st.session_state.teams[team_name]
        
        # Get the player data
        player = next((p for p in st.session_state.players if p['name'] == player_name), None)
        if not player:
            return False
        
        if new_role == 'Captain':
            # Clear existing captain if any
            if team['captain'] and team['captain'] != player_name:
                team['captain'] = None
            team['captain'] = player_name
            
            # Ensure player is marked as sold to this team
            player['team'] = team_name
            
            # Add to team's players list if not already there
            if not any(p['name'] == player_name for p in team['players']):
                if player['price'] == 0:
                    player['price'] = 50  # Default price if not set
                team['players'].append({
                    'name': player_name,
                    'type': player['type'],
                    'price': player['price'],
                    'role': 'Captain'
                })
            
            return True
        elif new_role == 'Vice-Captain':
            # Clear existing vice-captain if any
            if team['vice_captain'] and team['vice_captain'] != player_name:
                team['vice_captain'] = None
            team['vice_captain'] = player_name
            
            # Ensure player is marked as sold to this team
            player['team'] = team_name
            
            # Add to team's players list if not already there
            if not any(p['name'] == player_name for p in team['players']):
                if player['price'] == 0:
                    player['price'] = 50  # Default price if not set
                team['players'].append({
                    'name': player_name,
                    'type': player['type'],
                    'price': player['price'],
                    'role': 'Vice-Captain'
                })
            
            return True
    return False

def get_player_by_name(player_name):
    """Get player data by name"""
    for player in st.session_state.players:
        if player['name'] == player_name:
            return player
    return None

def get_team_status(team_data):
    """Get team completion status
    
    Note: The 11 players count INCLUDES the captain and vice-captain.
    A team is considered complete when it has:
    - 11 total players (including captain and vice-captain)
    - 1 designated captain
    - 1 designated vice-captain
    """
    # Count players already auctioned/sold
    total_players = len(team_data['players'])
    
    # Count pre-assigned but not yet auctioned captain and vice-captain
    captain = team_data.get('captain')
    vice_captain = team_data.get('vice_captain')
    
    # Check if captain is already in players list (already auctioned)
    captain_in_list = any(p['name'] == captain for p in team_data['players']) if captain else False
    vice_captain_in_list = any(p['name'] == vice_captain for p in team_data['players']) if vice_captain else False
    
    # Count pre-assigned roles that aren't yet in the players list
    pre_assigned_count = 0
    if captain and not captain_in_list:
        pre_assigned_count += 1
    if vice_captain and not vice_captain_in_list:
        pre_assigned_count += 1
    
    # Total includes both auctioned players and pre-assigned roles
    effective_total = total_players + pre_assigned_count
    
    has_captain = captain is not None
    has_vice_captain = vice_captain is not None
    
    return {
        'total': effective_total,
        'complete': effective_total == 11 and has_captain and has_vice_captain,
        'has_captain': has_captain,
        'has_vice_captain': has_vice_captain,
        'captain': captain,
        'vice_captain': vice_captain
    }

def search_players(query):
    """Search for players by name - returns all matches"""
    if not query:
        return []
    
    query_lower = query.lower()
    matches = []
    for idx, player in enumerate(st.session_state.players):
        if query_lower in player['name'].lower():
            matches.append(idx)
    return matches

def create_team_excel(team_name, team_data):
    """Create Excel file for a specific team"""
    players_data = []
    
    for player_dict in team_data['players']:
        players_data.append({
            'Player Name': player_dict['name'],
            'Player Type': player_dict['type'],
            'Role': player_dict['role'],
            'Price (Lakhs)': player_dict['price']
        })
    
    df = pd.DataFrame(players_data)
    
    # Create Excel file in memory
    output = BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, sheet_name=team_name, index=False)
        
        # Add summary
        status = get_team_status(team_data)
        summary_df = pd.DataFrame({
            'Metric': ['Total Players', 'Captain', 'Vice-Captain', 'Total Spent', 'Remaining Budget', 'Team Complete'],
            'Value': [
                status['total'],
                '✓' if status['has_captain'] else '✗',
                '✓' if status['has_vice_captain'] else '✗',
                f"₹{team_data['spent']}L",
                f"₹{team_data['budget']}L",
                '✓' if status['complete'] else '✗'
            ]
        })
        summary_df.to_excel(writer, sheet_name='Summary', index=False)
    
    output.seek(0)
    return output

def create_all_players_excel():
    """Create Excel file for all players"""
    all_data = []
    
    for player in st.session_state.players:
        all_data.append({
            'Player Name': player['name'],
            'Player Type': player['type'],
            'Team': player['team'],
            'Price (Lakhs)': player['price'] if player['price'] > 0 else 'Unsold'
        })
    
    df = pd.DataFrame(all_data)
    
    # Create Excel file in memory
    output = BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, sheet_name='All Players', index=False)
        
        # Team-wise sheets
        for team_name, team_data in st.session_state.teams.items():
            if len(team_data['players']) > 0:
                team_players_data = [{
                    'Player Name': p['name'],
                    'Player Type': p['type'],
                    'Role': p['role'],
                    'Price (Lakhs)': p['price']
                } for p in team_data['players']]
                
                team_df = pd.DataFrame(team_players_data)
                team_df.to_excel(writer, sheet_name=team_name, index=False)
    
    output.seek(0)
    return output

# Main UI
st.title("🏏 Old City Cricket Auction System")

# Sidebar for configuration
with st.sidebar:
    st.header("⚙️ Configuration")
    
    # Navigation Menu
    page_mode = st.radio(
        "Navigation",
        ["🏏 Auction", "👑 Captains Display"],
        key="page_mode"
    )
    
    if page_mode == "👑 Captains Display":
        st.session_state.show_captains_page = True
    else:
        st.session_state.show_captains_page = False
    
    st.divider()
    
    # PPT Upload
    uploaded_file = st.file_uploader("Upload PowerPoint Presentation", type=['pptx'])
    
    if uploaded_file:
        if st.button("📊 Load Players from PPT"):
            with st.spinner("Parsing PowerPoint..."):
                st.session_state.players = parse_ppt(uploaded_file)
                st.success(f"✅ Loaded {len(st.session_state.players)} players!")
    
    st.divider()
    
    # Pre-assign Captain and Vice-Captain
    st.subheader("👑 Pre-assign Captain & Vice-Captain")
    st.write("Assign captain and vice-captain before auction. Roles will be auto-assigned when players are sold.")
    
    if st.session_state.players and st.session_state.teams:
        selected_team_pre = st.selectbox(
            "Select Team for Pre-assignment",
            options=list(st.session_state.teams.keys()),
            key="pre_assign_team"
        )
        
        if selected_team_pre:
            # Initialize if not exists
            if selected_team_pre not in st.session_state.pre_assigned_roles:
                st.session_state.pre_assigned_roles[selected_team_pre] = {
                    'captain': None,
                    'vice_captain': None
                }
            
            # Get all player names
            all_player_names = [p['name'] for p in st.session_state.players]
            
            st.markdown("### 👑 Captain Selection")
            
            # Captain search
            captain_search = st.text_input(
                "Search Captain",
                placeholder="Type to search...",
                key=f"captain_search_{selected_team_pre}"
            )
            
            if captain_search:
                matching_captains = [p for p in st.session_state.players if captain_search.lower() in p['name'].lower()]
                
                if matching_captains:
                    for player in matching_captains:
                        col1, col2, col3 = st.columns([1, 2, 1])
                        
                        with col1:
                            if player['image_bytes']:
                                img = bytes_to_image(player['image_bytes'])
                                st.image(img, use_container_width=True)
                            else:
                                st.write("No image")
                        
                        with col2:
                            st.write(f"**{player['name']}**")
                            st.write(f"*{player['type']}*")
                        
                        with col3:
                            if st.button("Select", key=f"select_captain_{selected_team_pre}_{player['name']}"):
                                # Get the old captain if exists
                                old_captain = st.session_state.pre_assigned_roles[selected_team_pre].get('captain')
                                if old_captain:
                                    # Reset old captain
                                    old_captain_player = next((p for p in st.session_state.players if p['name'] == old_captain), None)
                                    if old_captain_player:
                                        old_captain_player['team'] = 'Unsold'
                                    # Remove from team's players list
                                    st.session_state.teams[selected_team_pre]['players'] = [
                                        p for p in st.session_state.teams[selected_team_pre]['players']
                                        if p['name'] != old_captain
                                    ]
                                
                                # Assign new captain
                                st.session_state.pre_assigned_roles[selected_team_pre]['captain'] = player['name']
                                st.session_state.teams[selected_team_pre]['captain'] = player['name']
                                player['team'] = selected_team_pre
                                st.success(f"✅ Captain: {player['name']}")
                                st.rerun()
            
            # Show current captain
            current_captain = st.session_state.pre_assigned_roles[selected_team_pre].get('captain')
            if current_captain:
                st.info(f"Current Captain: 👑 {current_captain}")
                if st.button("Clear Captain", key=f"clear_captain_{selected_team_pre}"):
                    # Reset old captain
                    old_captain_player = next((p for p in st.session_state.players if p['name'] == current_captain), None)
                    if old_captain_player:
                        old_captain_player['team'] = 'Unsold'
                    # Remove from team's players list
                    st.session_state.teams[selected_team_pre]['players'] = [
                        p for p in st.session_state.teams[selected_team_pre]['players']
                        if p['name'] != current_captain
                    ]
                    st.session_state.pre_assigned_roles[selected_team_pre]['captain'] = None
                    st.session_state.teams[selected_team_pre]['captain'] = None
                    st.rerun()
            
            st.divider()
            st.markdown("### 🥈 Vice-Captain Selection")
            
            # Vice-Captain search
            vc_search = st.text_input(
                "Search Vice-Captain",
                placeholder="Type to search...",
                key=f"vc_search_{selected_team_pre}"
            )
            
            if vc_search:
                matching_vcs = [p for p in st.session_state.players if vc_search.lower() in p['name'].lower()]
                
                if matching_vcs:
                    for player in matching_vcs:
                        col1, col2, col3 = st.columns([1, 2, 1])
                        
                        with col1:
                            if player['image_bytes']:
                                img = bytes_to_image(player['image_bytes'])
                                st.image(img, use_container_width=True)
                            else:
                                st.write("No image")
                        
                        with col2:
                            st.write(f"**{player['name']}**")
                            st.write(f"*{player['type']}*")
                        
                        with col3:
                            if st.button("Select", key=f"select_vc_{selected_team_pre}_{player['name']}"):
                                # Get the old vice-captain if exists
                                old_vc = st.session_state.pre_assigned_roles[selected_team_pre].get('vice_captain')
                                if old_vc:
                                    # Reset old vice-captain
                                    old_vc_player = next((p for p in st.session_state.players if p['name'] == old_vc), None)
                                    if old_vc_player:
                                        old_vc_player['team'] = 'Unsold'
                                    # Remove from team's players list
                                    st.session_state.teams[selected_team_pre]['players'] = [
                                        p for p in st.session_state.teams[selected_team_pre]['players']
                                        if p['name'] != old_vc
                                    ]
                                
                                # Assign new vice-captain
                                st.session_state.pre_assigned_roles[selected_team_pre]['vice_captain'] = player['name']
                                st.session_state.teams[selected_team_pre]['vice_captain'] = player['name']
                                player['team'] = selected_team_pre
                                st.success(f"✅ Vice-Captain: {player['name']}")
                                st.rerun()
            
            # Show current vice-captain
            current_vc = st.session_state.pre_assigned_roles[selected_team_pre].get('vice_captain')
            if current_vc:
                st.info(f"Current Vice-Captain: 🥈 {current_vc}")
                if st.button("Clear Vice-Captain", key=f"clear_vc_{selected_team_pre}"):
                    # Reset old vice-captain
                    old_vc_player = next((p for p in st.session_state.players if p['name'] == current_vc), None)
                    if old_vc_player:
                        old_vc_player['team'] = 'Unsold'
                    # Remove from team's players list
                    st.session_state.teams[selected_team_pre]['players'] = [
                        p for p in st.session_state.teams[selected_team_pre]['players']
                        if p['name'] != current_vc
                    ]
                    st.session_state.pre_assigned_roles[selected_team_pre]['vice_captain'] = None
                    st.session_state.teams[selected_team_pre]['vice_captain'] = None
                    st.rerun()
    
    st.divider()
    
    # Team Configuration
    st.subheader("Team Setup")
    num_teams = st.number_input("Number of Teams", min_value=2, max_value=10, value=4)
    
    team_names = []
    for i in range(num_teams):
        team_name = st.text_input(f"Team {i+1} Name", value=f"Team {i+1}", key=f"team_{i}")
        team_names.append(team_name)
    
    initial_budget = st.number_input("Initial Budget per Team (Lakhs)", min_value=10, value=100)
    
    if st.button("🎯 Initialize Teams"):
        # Check if team names have changed
        old_team_names = set(st.session_state.teams.keys()) if st.session_state.teams else set()
        new_team_names = set(team_names)
        
        # If team names have changed, reset teams
        if old_team_names != new_team_names:
            st.session_state.teams = {}
        
        st.session_state.team_names = team_names
        st.session_state.initial_budget = initial_budget
        st.session_state.teams = initialize_teams()
        
        # Reset pre-assigned roles if team names changed
        if old_team_names != new_team_names:
            st.session_state.pre_assigned_roles = {}
        
        st.success("✅ Teams initialized!")
        st.rerun()
    
    st.divider()
    
    # Rollback options
    st.subheader("⏮️ Rollback Options")
    
    rollback_option = st.radio(
        "Rollback Type:",
        ["Last Auction", "Specific Player"],
        key="rollback_type"
    )
    
    if rollback_option == "Last Auction":
        if st.button("⏮️ Rollback Last", type="secondary"):
            rollback_last_auction()
            st.rerun()
    else:
        # Get sold players
        sold_players = [(idx, p) for idx, p in enumerate(st.session_state.players) if p['team'] != 'Unsold']
        
        if sold_players:
            player_options = [f"{p['name']} - {p['team']} (₹{p['price']}L)" for idx, p in sold_players]
            selected_player = st.selectbox("Select Player to Rollback:", player_options)
            
            if st.button("⏮️ Rollback Selected", type="secondary"):
                selected_idx = sold_players[player_options.index(selected_player)][0]
                rollback_player_auction(selected_idx)
                st.rerun()
        else:
            st.info("No players have been sold yet.")
    
    st.divider()
    
    # Export Options
    st.subheader("📥 Export Data")
    
    if st.session_state.teams:
        # Download all players
        if st.button("📊 Download All Players"):
            excel_data = create_all_players_excel()
            st.download_button(
                label="💾 Download Excel",
                data=excel_data,
                file_name=f"all_players_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
        
        st.divider()
        
        # Download team-wise
        st.write("**Team-wise Downloads:**")
        for team_name, team_data in st.session_state.teams.items():
            if len(team_data['players']) > 0:
                excel_data = create_team_excel(team_name, team_data)
                st.download_button(
                    label=f"💾 {team_name}",
                    data=excel_data,
                    file_name=f"{team_name}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key=f"download_{team_name}"
                )

# Main content area
if st.session_state.show_captains_page:
    # CAPTAINS DISPLAY PAGE - Enhanced PowerPoint Style
    st.markdown("""
        <style>
            body { margin: 0; padding: 0; }
            .main { padding: 0; }
            .block-container { padding-left: 1rem; padding-right: 1rem; padding-top: 0; padding-bottom: 0; }
            .stButton { margin: 0; }
        </style>
    """, unsafe_allow_html=True)
    
    # Premium Title Section
    st.markdown("""
        <div style="
            text-align: center; 
            padding: 25px 30px; 
            background: linear-gradient(135deg, #0f2027 0%, #203a43 50%, #2c5364 100%); 
            margin: -60px -60px 15px -60px;
            border-bottom: 4px solid #ffd700;
            box-shadow: 0 4px 15px rgba(0,0,0,0.3);
        ">
            <div style="margin-bottom: 8px;">
                <span style="font-size: 32px;">🏏</span>
            </div>
            <h1 style="
                color: white; 
                font-size: 52px; 
                margin: 5px 0; 
                font-weight: 900;
                letter-spacing: 2px;
                text-shadow: 2px 2px 4px rgba(0,0,0,0.5);
            ">OLD CITY CRICKET PREMIER LEAGUE</h1>
            <h2 style="
                color: #ffd700; 
                font-size: 36px; 
                margin: 8px 0; 
                font-weight: bold;
                text-shadow: 1px 1px 2px rgba(0,0,0,0.3);
            ">SEASON 4</h2>
            <div style="
                display: inline-block;
                background: rgba(255, 215, 0, 0.2);
                padding: 8px 20px;
                border-radius: 20px;
                margin-top: 8px;
            ">
                <p style="
                    color: #e0e0e0; 
                    font-size: 16px; 
                    margin: 0;
                    font-weight: 500;
                    letter-spacing: 1px;
                ">⭐ TEAM CAPTAINS & VICE-CAPTAINS ⭐</p>
            </div>
        </div>
    """, unsafe_allow_html=True)
    
    if st.session_state.teams:
        team_items = list(st.session_state.teams.items())
        
        for team_name, team_data in team_items:
            
            captain_name = team_data.get('captain')
            vice_captain_name = team_data.get('vice_captain')
            
            captain = get_player_by_name(captain_name) if captain_name else None
            vice_captain = get_player_by_name(vice_captain_name) if vice_captain_name else None
            
            # Enhanced Team Card - Full Width
            st.markdown(f"""
                <div style="
                    background: linear-gradient(135deg, #1a237e 0%, #283593 50%, #3949ab 100%);
                    padding: 18px;
                    border-radius: 12px;
                    text-align: center;
                    box-shadow: 0 8px 25px rgba(0,0,0,0.4), inset 0 1px 0 rgba(255,255,255,0.1);
                    border: 2px solid rgba(255, 215, 0, 0.3);
                    margin-bottom: 15px;
                ">
                    <div style="
                        background: linear-gradient(135deg, #ffd700 0%, #ffed4e 100%);
                        padding: 8px 16px;
                        border-radius: 20px;
                        margin-bottom: 12px;
                        display: inline-block;
                    ">
                        <h2 style="
                            color: #1a237e; 
                            margin: 0; 
                            font-size: 22px;
                            font-weight: 900;
                            letter-spacing: 1px;
                        ">{team_name.upper()}</h2>
                    </div>
            """, unsafe_allow_html=True)
            
            # Captain and Vice-Captain side by side
            captain_col, vc_col = st.columns(2, gap="small")
            
            # Captain Section - Enhanced
            with captain_col:
                if captain:
                    st.markdown("""
                        <div style="
                            text-align: center; 
                            padding: 10px; 
                            background: linear-gradient(135deg, rgba(255, 215, 0, 0.25), rgba(255, 241, 118, 0.15)); 
                            border-radius: 8px;
                            border: 2px solid rgba(255, 215, 0, 0.5);
                            margin-bottom: 8px;
                        ">
                            <h4 style="
                                color: #ffd700; 
                                margin: 3px 0; 
                                font-size: 14px;
                                font-weight: bold;
                                text-shadow: 1px 1px 2px rgba(0,0,0,0.3);
                            ">👑 CAPTAIN 👑</h4>
                        </div>
                    """, unsafe_allow_html=True)
                    
                    if captain['image_bytes']:
                        img = bytes_to_image(captain['image_bytes'])
                        st.image(img, use_container_width=True)
                    
                    st.markdown(f"""
                        <div style="
                            text-align: center; 
                            margin-top: 6px;
                            background: rgba(255, 255, 255, 0.05);
                            padding: 8px;
                            border-radius: 6px;
                        ">
                            <h4 style="
                                color: #fff;
                                margin: 2px 0; 
                                font-size: 13px;
                                font-weight: 700;
                            ">{captain['name']}</h4>
                            <p style="
                                color: #e0e0e0; 
                                margin: 2px 0; 
                                font-size: 11px;
                                font-style: italic;
                            ">{captain['type']}</p>
                        </div>
                    """, unsafe_allow_html=True)
                else:
                    st.markdown("""
                        <div style="
                            text-align: center; 
                            padding: 24px 8px; 
                            background: rgba(200, 200, 200, 0.1); 
                            border-radius: 8px;
                            border: 2px dashed rgba(255, 255, 255, 0.3);
                        ">
                            <p style="
                                color: #999; 
                                margin: 0; 
                                font-size: 12px;
                                font-weight: 600;
                            ">👑<br>CAPTAIN<br>NOT ASSIGNED</p>
                        </div>
                    """, unsafe_allow_html=True)
            
            # Vice-Captain Section - Enhanced
            with vc_col:
                if vice_captain:
                    st.markdown("""
                        <div style="
                            text-align: center; 
                            padding: 10px; 
                            background: linear-gradient(135deg, rgba(192, 192, 192, 0.25), rgba(211, 211, 211, 0.15)); 
                            border-radius: 8px;
                            border: 2px solid rgba(192, 192, 192, 0.5);
                            margin-bottom: 8px;
                        ">
                            <h4 style="
                                color: #c0c0c0; 
                                margin: 3px 0; 
                                font-size: 14px;
                                font-weight: bold;
                                text-shadow: 1px 1px 2px rgba(0,0,0,0.3);
                            ">🥈 VICE-CAPTAIN 🥈</h4>
                        </div>
                    """, unsafe_allow_html=True)
                    
                    if vice_captain['image_bytes']:
                        img = bytes_to_image(vice_captain['image_bytes'])
                        st.image(img, use_container_width=True)
                    
                    st.markdown(f"""
                        <div style="
                            text-align: center; 
                            margin-top: 6px;
                            background: rgba(255, 255, 255, 0.05);
                            padding: 8px;
                            border-radius: 6px;
                        ">
                            <h4 style="
                                color: #fff;
                                margin: 2px 0; 
                                font-size: 13px;
                                font-weight: 700;
                            ">{vice_captain['name']}</h4>
                            <p style="
                                color: #e0e0e0; 
                                margin: 2px 0; 
                                font-size: 11px;
                                font-style: italic;
                            ">{vice_captain['type']}</p>
                        </div>
                    """, unsafe_allow_html=True)
                else:
                    st.markdown("""
                        <div style="
                            text-align: center; 
                            padding: 24px 8px; 
                            background: rgba(200, 200, 200, 0.1); 
                            border-radius: 8px;
                            border: 2px dashed rgba(255, 255, 255, 0.3);
                        ">
                            <p style="
                                color: #999; 
                                margin: 0; 
                                font-size: 12px;
                                font-weight: 600;
                            ">🥈<br>VICE-CAPTAIN<br>NOT ASSIGNED</p>
                        </div>
                    """, unsafe_allow_html=True)
            
            st.markdown("</div>", unsafe_allow_html=True)
    else:
        st.markdown("""
            <div style="
                text-align: center;
                padding: 40px;
                background: linear-gradient(135deg, rgba(26, 35, 126, 0.1), rgba(57, 73, 171, 0.1));
                border-radius: 12px;
                border: 2px dashed rgba(102, 126, 234, 0.5);
            ">
                <p style="
                    color: #666;
                    font-size: 18px;
                    margin: 0;
                    font-weight: 500;
                ">📋 No teams configured yet. Please set up teams in the sidebar.</p>
            </div>
        """, unsafe_allow_html=True)

elif st.session_state.players:
    # Search Bar
    st.header("🔍 Search Player")
    
    search_query = st.text_input(
        "Type player name", 
        placeholder="Start typing to search...",
        key="search_input"
    )
    
    # Show suggestions as user types
    if search_query:
        matching_indices = search_players(search_query)
        
        if matching_indices:
            st.write(f"**Found {len(matching_indices)} player(s):**")
            
            # Show all matching players as options
            player_names = [
                f"{st.session_state.players[idx]['name']} ({st.session_state.players[idx]['type']}) - {st.session_state.players[idx]['team']}"
                for idx in matching_indices
            ]
            
            selected_player_name = st.selectbox(
                "Select a player:",
                options=player_names,
                key="player_selector"
            )
            
            col1, col2 = st.columns([1, 4])
            with col1:
                if st.button("🔍 View Player", type="primary"):
                    selected_idx = matching_indices[player_names.index(selected_player_name)]
                    st.session_state.search_mode = True
                    st.session_state.searched_player = selected_idx
                    st.session_state.search_results = matching_indices
                    st.session_state.selected_search_index = matching_indices.index(selected_idx)
                    st.rerun()
            
            with col2:
                if st.session_state.search_mode and st.button("❌ Clear Search"):
                    st.session_state.search_mode = False
                    st.session_state.searched_player = None
                    st.session_state.search_results = []
                    st.rerun()
        else:
            st.warning("❌ No players found matching your search.")
    
    elif st.session_state.search_mode:
        if st.button("❌ Clear Search"):
            st.session_state.search_mode = False
            st.session_state.searched_player = None
            st.session_state.search_results = []
            st.rerun()
    
    st.divider()
    
    # Display mode
    if st.session_state.search_mode and st.session_state.searched_player is not None:
        # SEARCH MODE - Only show player name, image, and type in a clean block
        player = st.session_state.players[st.session_state.searched_player]
        
        # Navigation for multiple search results
        if len(st.session_state.search_results) > 1:
            st.info(f"Showing {st.session_state.selected_search_index + 1} of {len(st.session_state.search_results)} matching players")
            
            nav_col1, nav_col2, nav_col3 = st.columns([1, 2, 1])
            
            with nav_col1:
                if st.button("⬅️ Previous Match") and st.session_state.selected_search_index > 0:
                    st.session_state.selected_search_index -= 1
                    st.session_state.searched_player = st.session_state.search_results[st.session_state.selected_search_index]
                    st.rerun()
            
            with nav_col3:
                if st.button("Next Match ➡️") and st.session_state.selected_search_index < len(st.session_state.search_results) - 1:
                    st.session_state.selected_search_index += 1
                    st.session_state.searched_player = st.session_state.search_results[st.session_state.selected_search_index]
                    st.rerun()
        
        # Create a centered container with custom styling
        st.markdown("---")
        
        # Center the content
        col_left, col_center, col_right = st.columns([1, 2, 1])
        
        with col_center:
            # Player card styling
            st.markdown(f"""
                <div style="
                    background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
                    padding: 30px;
                    border-radius: 15px;
                    text-align: center;
                    box-shadow: 0 10px 25px rgba(0,0,0,0.2);
                ">
                    <h1 style="color: white; margin-bottom: 10px;">{player['name']}</h1>
                    <h3 style="color: #f0f0f0; margin-top: 0;">{player['type']}</h3>
                </div>
            """, unsafe_allow_html=True)
            
            st.write("")  # spacing
            
            if player['image_bytes']:
                img = bytes_to_image(player['image_bytes'])
                st.image(img, use_container_width=True)
            else:
                st.info("No image available")
            
            st.write("")  # spacing
            
            # Show current status
            if player['team'] != 'Unsold':
                st.warning(f"⚠️ Already sold to **{player['team']}** for **₹{player['price']}L**")
            
            # Auction controls in search mode
            st.markdown("### 🎯 Quick Auction")
            
            selected_team = st.selectbox(
                "Select Team",
                options=list(st.session_state.teams.keys()),
                key=f"search_team_select_{st.session_state.searched_player}"
            )
            
            bid_price = st.number_input(
                "Bid Price (Lakhs)",
                min_value=50,
                value=50,
                step=10,
                key=f"search_price_{st.session_state.searched_player}"
            )
            
            if st.button("✅ Sell Player", type="primary", key="search_sell_btn"):
                if sell_player(st.session_state.searched_player, selected_team, bid_price):
                    st.success(f"🎉 {player['name']} sold to {selected_team} for ₹{bid_price}L!")
                    # Clear search after selling
                    st.session_state.search_mode = False
                    st.session_state.searched_player = None
                    st.session_state.search_results = []
                    st.rerun()
        
        st.markdown("---")
    
    else:
        # NORMAL MODE - Full auction interface
        
        # Team Balance Display
        st.header("💰 Team Balances")
        cols = st.columns(len(st.session_state.teams))
        
        for idx, (team_name, team_data) in enumerate(st.session_state.teams.items()):
            with cols[idx]:
                status = get_team_status(team_data)
                
                # Color coding based on completion
                if status['complete']:
                    st.success(f"✅ {team_name}")
                elif status['total'] == 11:
                    st.warning(f"⚠️ {team_name}")
                else:
                    st.info(f"🔵 {team_name}")
                
                st.metric(
                    label="Budget",
                    value=f"₹{team_data['budget']}L",
                    delta=f"-₹{team_data['spent']}L" if team_data['spent'] > 0 else "No spending"
                )
                st.caption(f"Players: {status['total']}/11")
                
                # Captain and Vice-Captain status
                if status['has_captain']:
                    st.caption(f"👑 {status['captain']}")
                else:
                    st.caption("👑 No Captain")
                
                if status['has_vice_captain']:
                    st.caption(f"🥈 {status['vice_captain']}")
                else:
                    st.caption("🥈 No Vice-Captain")
        
        st.divider()
        
        # Player navigation
        col1, col2, col3 = st.columns([1, 3, 1])
        
        with col1:
            if st.button("⬅️ Previous") and st.session_state.current_player_index > 0:
                st.session_state.current_player_index -= 1
                st.rerun()
        
        with col2:
            st.write(f"**Player {st.session_state.current_player_index + 1} of {len(st.session_state.players)}**")
        
        with col3:
            if st.button("Next ➡️") and st.session_state.current_player_index < len(st.session_state.players) - 1:
                st.session_state.current_player_index += 1
                st.rerun()
        
        # Current player display
        current_player = st.session_state.players[st.session_state.current_player_index]
        
        st.header("🎯 Current Player")
        
        col1, col2 = st.columns([1, 2])
        
        with col1:
            if current_player['image_bytes']:
                img = bytes_to_image(current_player['image_bytes'])
                st.image(img, caption=current_player['name'], use_container_width=True)
            else:
                st.info("No image available")
        
        with col2:
            st.subheader(current_player['name'])
            st.write(f"**Type:** {current_player['type']}")
            st.write(f"**Status:** {current_player['team']}")
            
            if current_player['price'] > 0:
                st.write(f"**Sold Price:** ₹{current_player['price']}L")
            
            st.divider()
            
            # Auction controls
            st.subheader("Auction Controls")
            
            selected_team = st.selectbox(
                "Select Team",
                options=list(st.session_state.teams.keys()),
                key=f"team_select_{st.session_state.current_player_index}"
            )
            
            bid_price = st.number_input(
                "Bid Price (Lakhs)",
                min_value=50,
                value=50,
                step=10,
                key=f"price_{st.session_state.current_player_index}"
            )
            
            if st.button("✅ Sell Player", type="primary"):
                if sell_player(st.session_state.current_player_index, selected_team, bid_price):
                    st.success(f"🎉 {current_player['name']} sold to {selected_team} for ₹{bid_price}L!")
                    st.rerun()
        
        # Players summary
        st.divider()
        st.header("📋 All Players Summary")
        
        for idx, player in enumerate(st.session_state.players):
            status_color = "🟢" if player['team'] != 'Unsold' else "🔴"
            st.write(f"{status_color} **{player['name']}** ({player['type']}) - {player['team']}" + 
                    (f" - ₹{player['price']}L" if player['price'] > 0 else ""))
        
        # Team Management Section
        st.divider()
        st.header("👥 Team Management")
        
        selected_team_mgmt = st.selectbox(
            "Select Team to Manage",
            options=list(st.session_state.teams.keys()),
            key="team_mgmt_select"
        )
        
        if selected_team_mgmt:
            team_data = st.session_state.teams[selected_team_mgmt]
            status = get_team_status(team_data)
            
            # Team status display
            col1, col2, col3 = st.columns(3)
            with col1:
                st.metric("Total Players", f"{status['total']}/11")
            with col2:
                st.metric("Captain", "✓" if status['has_captain'] else "✗")
            with col3:
                st.metric("Vice-Captain", "✓" if status['has_vice_captain'] else "✗")
            
            if status['complete']:
                st.success("✅ Team is complete with Captain and Vice-Captain!")
            elif status['total'] == 11:
                st.warning("⚠️ Team has 11 players but missing Captain or Vice-Captain")
            elif status['total'] < 11:
                st.info(f"ℹ️ Team needs {11 - status['total']} more player(s)")
            else:
                st.error("❌ Team has more than 11 players!")
            
            st.divider()
            
            # Player role management
            if team_data['players']:
                st.subheader(f"{selected_team_mgmt} - Player Roles")
                
                for idx, player_dict in enumerate(team_data['players']):
                    # Get the full player data from global players list
                    player = next((p for p in st.session_state.players if p['name'] == player_dict['name']), None)
                    if not player:
                        continue
                    
                    col1, col2, col3 = st.columns([2, 1, 1])
                    
                    # Determine current role (refresh from session state)
                    team_data = st.session_state.teams[selected_team_mgmt]
                    if team_data['captain'] == player_dict['name']:
                        current_role = 'Captain'
                        role_emoji = "👑"
                    elif team_data['vice_captain'] == player_dict['name']:
                        current_role = 'Vice-Captain'
                        role_emoji = "🥈"
                    else:
                        current_role = 'Player'
                        role_emoji = "⚽"
                    
                    with col1:
                        st.write(f"{role_emoji} **{player_dict['name']}** ({player['type']}) - ₹{player['price']}L")
                    
                    with col2:
                        st.write(f"*{current_role}*")
                    
                    with col3:
                        new_role = st.selectbox(
                            "Change Role",
                            options=['Player', 'Captain', 'Vice-Captain'],
                            index=['Player', 'Captain', 'Vice-Captain'].index(current_role),
                            key=f"role_{selected_team_mgmt}_{player_dict['name']}_{idx}"
                        )
                        
                        if new_role != current_role:
                            if st.button("Update", key=f"update_{selected_team_mgmt}_{player_dict['name']}_{idx}"):
                                if new_role == 'Player':
                                    # Clear captain/vice-captain
                                    if st.session_state.teams[selected_team_mgmt]['captain'] == player_dict['name']:
                                        st.session_state.teams[selected_team_mgmt]['captain'] = None
                                    if st.session_state.teams[selected_team_mgmt]['vice_captain'] == player_dict['name']:
                                        st.session_state.teams[selected_team_mgmt]['vice_captain'] = None
                                else:
                                    update_player_role(selected_team_mgmt, player_dict['name'], new_role)
                                st.success(f"Updated {player_dict['name']} to {new_role}")
                                st.rerun()
            else:
                st.info("No players in this team yet.")
        
        # View Teams Players List
        st.divider()
        st.header("📋 View Teams Players List")
        
        view_option = st.radio(
            "Select view option:",
            ["All Teams", "Specific Team"],
            horizontal=True
        )
        
        if view_option == "All Teams":
            # Display all teams with their players
            for team_name, team_data in st.session_state.teams.items():
                with st.expander(f"🏏 {team_name}", expanded=False):
                    status = get_team_status(team_data)
                    
                    # Team summary
                    st.write(f"**👑 Captain:** {status['captain'] if status['captain'] else '❌ Not Assigned'}")
                    st.write(f"**🥈 Vice-Captain:** {status['vice_captain'] if status['vice_captain'] else '❌ Not Assigned'}")
                    
                    st.divider()
                    
                    # Metrics
                    col1, col2 = st.columns(2)
                    with col1:
                        st.metric("Total Players", f"{status['total']}/11")
                    with col2:
                        st.metric("Budget Left", f"₹{team_data['budget']}L")
                    
                    st.divider()
                    
                    if team_data['players']:
                        st.subheader("Sold List")
                        
                        for idx, player_dict in enumerate(team_data['players'], 1):
                            role_icon = ""
                            if player_dict['name'] == status['captain']:
                                role_icon = "👑 "
                            elif player_dict['name'] == status['vice_captain']:
                                role_icon = "🥈 "
                            else:
                                role_icon = "⚽ "
                            
                            st.write(f"{idx}. {role_icon}**{player_dict['name']}** ({player_dict['type']}) - ₹{player_dict['price']}L")
                    else:
                        st.info("No players in this team yet.")
        
        else:
            # Display specific team
            selected_view_team = st.selectbox(
                "Select Team to View",
                options=list(st.session_state.teams.keys()),
                key="view_team_select"
            )
            
            if selected_view_team:
                team_data = st.session_state.teams[selected_view_team]
                status = get_team_status(team_data)
                
                st.subheader(f"🏏 {selected_view_team} - Squad Details")
                
                # Team summary - Captain and Vice-Captain on separate lines
                st.write(f"**👑 Captain:** {status['captain'] if status['captain'] else '❌ Not Assigned'}")
                st.write(f"**🥈 Vice-Captain:** {status['vice_captain'] if status['vice_captain'] else '❌ Not Assigned'}")
                
                st.divider()
                
                # Metrics for other details
                col1, col2, col3, col4 = st.columns(4)
                with col1:
                    st.metric("Total Players", f"{status['total']}/11")
                with col2:
                    st.metric("Budget Left", f"₹{team_data['budget']}L")
                with col3:
                    st.metric("Total Spent", f"₹{team_data['spent']}L")
                with col4:
                    st.metric("Remaining Slots", 11 - status['total'])
                
                st.divider()
                
                if team_data['players']:
                    # Create a nice table view
                    st.write("**Sold List:**")
                    
                    player_list = []
                    
                    for idx, player_dict in enumerate(team_data['players'], 1):
                        role = ""
                        if player_dict['name'] == status['captain']:
                            role = "👑 Captain"
                        elif player_dict['name'] == status['vice_captain']:
                            role = "🥈 Vice-Captain"
                        else:
                            role = "⚽ Player"
                        
                        player_list.append({
                            'Role': role,
                            'Player Name': player_dict['name'],
                            'Type': player_dict['type'],
                            'Price (₹L)': player_dict['price']
                        })
                    
                    if player_list:
                        import pandas as pd
                        df = pd.DataFrame(player_list)
                        st.dataframe(df, use_container_width=True, hide_index=True)
                else:
                    st.info("No players in this team yet.")

else:
    st.info("👆 Please upload a PowerPoint presentation to begin the auction!")
    st.markdown("""
    ### Instructions:
    1. Upload a PowerPoint file with player information
    2. Each slide should contain:
       - Player name (text)
       - Player type (text, e.g., Batsman, Bowler, All-rounder)
       - Player image
    3. Configure teams in the sidebar
    4. Start the auction!
    
    ### Features:
    - 🔍 Search players by name (displays only name, image, and type)
    - 💰 Real-time team balance tracking
    - ⏮️ Rollback auction transactions
    - 📥 Export data to Excel (team-wise and all players)
    """)
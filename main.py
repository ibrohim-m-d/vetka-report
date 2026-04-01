import json
import os
import urllib.error
import urllib.request
from datetime import date, datetime, timedelta
from pathlib import Path

# configuration constants for simplified operation
ONLY_BRANCH_ID = "1242"  # only include groups whose name contains this ID
ONLY_GOOGLE_SHEETS = True  # skip Excel export when running in Sheets-only mode


try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
    from openpyxl.formatting.rule import ColorScaleRule
    from openpyxl.utils import get_column_letter
    OPENPYXL_AVAILABLE = True
except ImportError:
    OPENPYXL_AVAILABLE = False


def load_dotenv(path: Path) -> None:
    if not path.exists():
        return
    for line in path.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        key = key.strip()
        value = value.strip().strip("\"'")
        os.environ.setdefault(key, value)


def parse_iso_datetime(value: str) -> datetime | None:
    if not value:
        return None
    try:
        if value.endswith("Z"):
            value = value[:-1] + "+00:00"
        return datetime.fromisoformat(value)
    except ValueError:
        return None


def is_duration(value: str) -> bool:
    parts = value.split(":")
    if len(parts) != 3:
        return False
    try:
        int(parts[0])
        int(parts[1])
        int(parts[2])
        return True
    except ValueError:
        return False


def duration_to_seconds(value: str) -> int:
    hours, minutes, seconds = (int(part) for part in value.split(":"))
    return hours * 3600 + minutes * 60 + seconds


# Weekday mapping from English to Russian
WEEKDAY_MAP = {
    "Mon": "Пн",
    "Tue": "Вт",
    "Wed": "Ср",
    "Thu": "Чт",
    "Fri": "Пт",
    "Sat": "Сб",
    "Sun": "Вс"
}


def seconds_to_duration(seconds: float) -> str:
    total_seconds = int(round(seconds))
    hours = total_seconds // 3600
    minutes = (total_seconds % 3600) // 60
    return f"{hours:02d}:{minutes:02d}"


def fetch_agent_data(yesterday: date) -> dict | None:
    """Fetch agent data from the agents API."""
    url = f"http://csv.ccenter.uz:5000/csv-to-json/day_by?columns=0,2,3,4,15,11&year={yesterday.year}&month={yesterday.month}&day={yesterday.day}"
    try:
        with urllib.request.urlopen(url, timeout=60) as response:
            body = response.read().decode("utf-8")
            return json.loads(body)
    except (urllib.error.HTTPError, urllib.error.URLError, json.JSONDecodeError):
        return None


def fetch_monthly_agent_idle_time(first_of_month: date, last_of_month: date) -> dict[str, int]:
    """
    Fetch agent idle time for entire month.
    Returns dict with FullName -> total_idle_seconds
    """
    agent_idle_totals: dict[str, int] = {}
    
    total_days = (last_of_month - first_of_month).days + 1
    print(f"Fetching monthly idle time data ({total_days} days)...")
    
    # Iterate through each day of the month
    current_date = first_of_month
    day_count = 0
    while current_date <= last_of_month:
        day_count += 1
        print(f"  Day {day_count}/{total_days}: {current_date.isoformat()}", end="\r")
        url = f"http://csv.ccenter.uz:5000/csv-to-json/day_by?columns=3,11&year={current_date.year}&month={current_date.month}&day={current_date.day}"
        try:
            with urllib.request.urlopen(url, timeout=60) as response:
                body = response.read().decode("utf-8")
                data = json.loads(body)
                
                if isinstance(data, dict) and "data" in data:
                    for item in data["data"]:
                        if isinstance(item, dict):
                            full_name = item.get("FullName", "")
                            idle_duration_str = item.get("IdleDuration", "00:00:00")
                            
                            if full_name:
                                try:
                                    idle_seconds = duration_to_seconds(idle_duration_str)
                                    agent_idle_totals[full_name] = agent_idle_totals.get(full_name, 0) + idle_seconds
                                except (ValueError, IndexError):
                                    pass
        except (urllib.error.HTTPError, urllib.error.URLError, json.JSONDecodeError):
            pass
        
        current_date += timedelta(days=1)
    
    print(f"  Completed: {total_days}/{total_days} days" + " " * 20)
    return agent_idle_totals


def fetch_hourly_agent_idle_time(first_of_month: date, last_of_month: date) -> dict[tuple[str, date, int], int]:
    """
    Fetch agent idle time for entire month broken down by hour.
    Returns dict with (FullName, date, hour) -> idle_seconds for that specific date/hour
    Only includes agents who were actually working (FullDuration > 0)
    """
    agent_hourly_idle: dict[tuple[str, date, int], int] = {}
    
    total_days = (last_of_month - first_of_month).days + 1
    total_calls = total_days * 24
    print(f"Fetching hourly idle time data ({total_days} days × 24 hours = {total_calls} API calls)...")
    
    # Iterate through each day and hour of the month
    current_date = first_of_month
    day_count = 0
    call_count = 0
    while current_date <= last_of_month:
        day_count += 1
        
        for hour in range(24):
            call_count += 1
            print(f"  Progress: {call_count}/{total_calls} ({day_count}/{total_days} days) - {current_date.isoformat()} {hour:02d}:00", end="\r")
            # Fetch columns: 3=FullName, 11=IdleDuration, 14=FullDuration
            url = f"http://csv.ccenter.uz:5000/csv-to-json/hour_by?columns=3,11,14&year={current_date.year}&month={current_date.month}&day={current_date.day}&hour={hour}"
            try:
                with urllib.request.urlopen(url, timeout=60) as response:
                    body = response.read().decode("utf-8")
                    data = json.loads(body)
                    
                    if isinstance(data, dict) and "data" in data:
                        for item in data["data"]:
                            if isinstance(item, dict):
                                full_name = item.get("FullName", "")
                                idle_duration_str = item.get("IdleDuration", "00:00:00")
                                full_duration_str = item.get("FullDuration", "00:00:00")
                                
                                if full_name:
                                    try:
                                        # Only include agents who were actually working (FullDuration > 0)
                                        full_duration_seconds = duration_to_seconds(full_duration_str)
                                        if full_duration_seconds > 0:
                                            idle_seconds = duration_to_seconds(idle_duration_str)
                                            key = (full_name, current_date, hour)
                                            # Store idle time for THIS specific date/hour
                                            agent_hourly_idle[key] = idle_seconds
                                    except (ValueError, IndexError):
                                        pass
            except (urllib.error.HTTPError, urllib.error.URLError, json.JSONDecodeError):
                pass
        
        current_date += timedelta(days=1)
    
    print(f"  Completed: {total_calls}/{total_calls} API calls" + " " * 50)
    return agent_hourly_idle


def assign_agents_to_branches(agents_data: dict, branches_config: dict, monthly_idle_times: dict[str, int] | None = None) -> dict[str, list[tuple[str, int]]]:
    """
    Assign agents to branches based on group skills.
    Returns dict with branch_name -> list of (agent_login, idle_seconds)
    """
    if monthly_idle_times is None:
        monthly_idle_times = {}
    
    # Create a mapping of group_name to branch_name
    group_to_branch: dict[str, str] = {}
    for branch_name, groups in branches_config.items():
        for group_name in groups.keys():
            group_to_branch[group_name] = branch_name
    
    # Initialize branch agents
    branch_agents: dict[str, list[tuple[str, int]]] = {}
    for branch_name in branches_config.keys():
        branch_agents[branch_name] = []
    
    agents_list = agents_data.get("data", []) if isinstance(agents_data, dict) else []
    
    for agent in agents_list:
        if not isinstance(agent, dict):
            continue
        
        login = agent.get("login", "")
        full_name = agent.get("FullName", "")
        group_skills_str = agent.get("GroupSkills", "")
        
        # Get idle time from monthly data using FullName
        idle_seconds = monthly_idle_times.get(full_name, 0)
        
        # Parse group skills: "group1 - priority1, group2 - priority2, ..."
        group_counts: dict[str, int] = {}
        group_priorities: dict[str, float] = {}
        
        for skill in group_skills_str.split(","):
            skill = skill.strip()
            if " - " not in skill:
                continue
            parts = skill.split(" - ")
            group_name = parts[0].strip()
            try:
                priority = float(parts[1].strip())
            except ValueError:
                priority = 0.0
            
            if group_name:
                group_counts[group_name] = group_counts.get(group_name, 0) + 1
                group_priorities[group_name] = group_priorities.get(group_name, 0.0) + priority
        
        # Count groups per branch
        branch_group_counts: dict[str, int] = {}
        branch_priorities: dict[str, float] = {}
        
        for group_name, count in group_counts.items():
            branch_name = group_to_branch.get(group_name, "Other")
            branch_group_counts[branch_name] = branch_group_counts.get(branch_name, 0) + count
            branch_priorities[branch_name] = branch_priorities.get(branch_name, 0.0) + group_priorities[group_name]
        
        # Determine which branch to assign the agent to
        if not branch_group_counts:
            continue
        
        # Find branch with most groups
        max_groups = max(branch_group_counts.values())
        branches_with_max = [b for b, count in branch_group_counts.items() if count == max_groups]
        
        # If multiple branches have same group count, choose by priority
        if len(branches_with_max) > 1:
            assigned_branch = max(branches_with_max, key=lambda b: branch_priorities.get(b, 0.0))
        else:
            assigned_branch = branches_with_max[0]
        
        if assigned_branch in branch_agents:
            branch_agents[assigned_branch].append((login, idle_seconds))
    
    return branch_agents


def calculate_branch_idle_times(branch_agents: dict[str, list[tuple[str, int]]], agent_hourly_idle: dict[tuple[str, date, int], int], branches_config: dict, agents_data: dict, days_in_month: int = 31, weekday_counts: dict[str, int] | None = None) -> tuple[dict[str, dict[tuple[str, int], int]], dict[str, dict[tuple[str, int], float]]]:
    """
    Calculate branch idle times by weekday and hour.
    Returns two dicts:
    1. branch_idle_total: branch -> (weekday, hour) -> total_idle_seconds (sum across all occurrences of that weekday)
    2. branch_idle_avg: branch -> (weekday, hour) -> avg_idle_seconds (average per agent who actually worked)
    """
    weekday_names_ru = ["Пн", "Вт", "Ср", "Чт", "Пт", "Сб", "Вс"]  # Russian abbreviations
    
    # Default weekday counts if not provided
    if weekday_counts is None:
        weekday_counts = {day: 4 for day in weekday_names_ru}  # Assume 4 occurrences each
    
    # Create mapping from login to FullName
    login_to_fullname: dict[str, str] = {}
    if isinstance(agents_data, dict) and "data" in agents_data:
        for agent in agents_data["data"]:
            if isinstance(agent, dict):
                login = agent.get("login", "")
                full_name = agent.get("FullName", "")
                if login and full_name:
                    login_to_fullname[login] = full_name
    
    # Map branch to agent full names
    branch_agents_names: dict[str, set[str]] = {}
    for branch_name, agents in branch_agents.items():
        branch_agents_names[branch_name] = set()
        for login, _ in agents:
            full_name = login_to_fullname.get(login)
            if full_name:
                branch_agents_names[branch_name].add(full_name)
    
    # Group agent_hourly_idle data by (weekday, hour) -> list of (date, {agent: idle_seconds})
    # This allows us to process each occurrence separately
    dates_by_weekday_hour: dict[tuple[str, int], dict[date, dict[str, int]]] = {}
    
    for (full_name, dt, hour), idle_seconds in agent_hourly_idle.items():
        weekday_ru = weekday_names_ru[dt.weekday()]
        key = (weekday_ru, hour)
        
        if key not in dates_by_weekday_hour:
            dates_by_weekday_hour[key] = {}
        if dt not in dates_by_weekday_hour[key]:
            dates_by_weekday_hour[key][dt] = {}
        
        dates_by_weekday_hour[key][dt][full_name] = idle_seconds
    
    branch_idle_total: dict[str, dict[tuple[str, int], int]] = {}
    branch_idle_avg: dict[str, dict[tuple[str, int], float]] = {}
    
    for branch_name in branches_config.keys():
        branch_idle_total[branch_name] = {}
        branch_idle_avg[branch_name] = {}
        
        # Get agents in this branch
        branch_agent_names = branch_agents_names.get(branch_name, set())
        
        # For each weekday and hour, calculate totals and averages
        for weekday_ru in weekday_names_ru:
            for hour in range(24):
                key = (weekday_ru, hour)
                
                # Get all occurrences of this weekday/hour
                occurrences = dates_by_weekday_hour.get(key, {})
                
                total_idle = 0
                occurrence_averages = []
                
                # For each occurrence (e.g., each Monday)
                for dt, agents_data_for_day in occurrences.items():
                    # Get idle times for branch agents who worked on this specific day/hour
                    working_agents_idle = []
                    for full_name in branch_agent_names:
                        if full_name in agents_data_for_day:
                            idle_seconds = agents_data_for_day[full_name]
                            working_agents_idle.append(idle_seconds)
                            total_idle += idle_seconds
                    
                    # Calculate average for this specific occurrence
                    if working_agents_idle:
                        occurrence_avg = sum(working_agents_idle) / len(working_agents_idle)
                        occurrence_averages.append(occurrence_avg)
                
                # Total idle time across all occurrences
                branch_idle_total[branch_name][key] = total_idle
                
                # Average of the occurrence averages
                if occurrence_averages:
                    branch_idle_avg[branch_name][key] = sum(occurrence_averages) / len(occurrence_averages)
                else:
                    branch_idle_avg[branch_name][key] = 0.0
    
    return branch_idle_total, branch_idle_avg


def extract_items(payload: object) -> list[dict]:
    if isinstance(payload, list):
        return [item for item in payload if isinstance(item, dict)]
    if isinstance(payload, dict):
        for key in ("rows", "data", "items", "result"):
            value = payload.get(key)
            if isinstance(value, list):
                return [item for item in value if isinstance(item, dict)]
    return []


def write_json(path: Path, payload: object) -> None:
    path.write_text(
        json.dumps(payload, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


def load_branches(path: Path) -> dict:
    """Load branch configuration from JSON file."""
    if not path.exists():
        return {}
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except (json.JSONDecodeError, IOError):
        return {}


def write_excel(path: Path, averages: list[dict], raw_items: list[dict], branch_agents: dict[str, list[tuple[str, int]]] | None = None, branch_idle_total: dict[str, dict[tuple[str, int], int]] | None = None, branch_idle_avg: dict[str, dict[tuple[str, int], float]] | None = None, agents_data: dict | None = None) -> None:
    if not OPENPYXL_AVAILABLE:
        print("Warning: openpyxl not installed. Skipping Excel export.")
        print("Install with: pip install openpyxl")
        return

    weekday_names = ["Пн", "Вт", "Ср", "Чт", "Пт", "Сб", "Вс"]
    
    # Load branches configuration
    branches_path = path.parent / "branches.json"
    branches_config = load_branches(branches_path)
    
    # Create a mapping of group_name to branch_name
    group_to_branch: dict[str, str] = {}
    for branch_name, groups in branches_config.items():
        for group_name in groups.keys():
            group_to_branch[group_name] = branch_name
    
    # Group data by group_name for service_level_percent
    groups_service_level: dict[str, dict[tuple[str, int], float | str]] = {}
    groups_served_incoming: dict[str, dict[tuple[str, int], float | str]] = {}
    
    for item in averages:
        group_name = item.get("group_name")
        weekday = item.get("weekday")
        hour = item.get("hour")
        service_level = item.get("service_level_percent", 0)
        served_incoming = item.get("served_incoming", 0)
        
        if group_name and weekday and hour is not None:
            if group_name not in groups_service_level:
                groups_service_level[group_name] = {}
                groups_served_incoming[group_name] = {}
            groups_service_level[group_name][(weekday, hour)] = service_level
            groups_served_incoming[group_name][(weekday, hour)] = served_incoming
    
    # Calculate average service level for each group (for sorting)
    group_averages: dict[str, float] = {}
    for group_name, data in groups_service_level.items():
        total = 0.0
        count = 0
        all_dashes = True
        for value in data.values():
            if value != "-":
                all_dashes = False
                total += float(value)
                count += 1
        if all_dashes:
            group_averages[group_name] = float('inf')  # Put all-dash groups at the end
        else:
            group_averages[group_name] = total / count if count > 0 else 0
    
    # Calculate total served_incoming for each group (for sorting Sheet 2)
    group_incoming_totals: dict[str, float] = {}
    for group_name, data in groups_served_incoming.items():
        total_incoming = 0.0
        for value in data.values():
            if isinstance(value, (int, float)):
                total_incoming += float(value)
        group_incoming_totals[group_name] = total_incoming
    
    # Sort groups: numeric averages first (low to high), then all-dash groups
    sorted_groups = sorted(groups_service_level.keys(), key=lambda g: group_averages[g])
    
    # Sort groups by total incoming (high to low) for Sheet 2
    sorted_groups_by_incoming = sorted(groups_served_incoming.keys(), key=lambda g: group_incoming_totals.get(g, 0), reverse=True)
    
    wb = Workbook()
    
    # Border style
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    # Sheet 1: Service Level % (sorted by average, all-dash groups at end)
    ws1 = wb.active
    ws1.title = "Уровень Сервиса %"
    current_row = 1
    
    for group_name in sorted_groups:
        # Group name header
        ws1.cell(current_row, 1, group_name)
        ws1.cell(current_row, 1).font = Font(bold=True, size=12)
        ws1.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=25)
        ws1.cell(current_row, 1).alignment = Alignment(horizontal="center", vertical="center")
        ws1.cell(current_row, 1).border = thin_border
        current_row += 1
        
        # Header row with hours
        ws1.cell(current_row, 1, "День недели")
        ws1.cell(current_row, 1).font = Font(bold=True)
        ws1.cell(current_row, 1).alignment = Alignment(horizontal="center", vertical="center")
        ws1.cell(current_row, 1).border = thin_border
        
        for hour in range(24):
            ws1.cell(current_row, hour + 2, hour)
            ws1.cell(current_row, hour + 2).font = Font(bold=True)
            ws1.cell(current_row, hour + 2).alignment = Alignment(horizontal="center", vertical="center")
            ws1.cell(current_row, hour + 2).border = thin_border
        current_row += 1
        
        # Data rows
        data_start_row = current_row
        for weekday in weekday_names:
            ws1.cell(current_row, 1, weekday)
            ws1.cell(current_row, 1).font = Font(bold=True)
            ws1.cell(current_row, 1).border = thin_border
            
            for hour in range(24):
                value = groups_service_level[group_name].get((weekday, hour), 0)
                cell = ws1.cell(current_row, hour + 2, value)
                
                # Check if value is "-" (when both missed_calls and served_incoming are 0)
                if value == "-":
                    cell.value = "-"
                    cell.fill = PatternFill(start_color="a4c2f4", end_color="a4c2f4", fill_type="solid")
                else:
                    cell.number_format = '##"%"'
                
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.border = thin_border
            current_row += 1
        
        # Apply conditional formatting (color scale) to data range
        data_end_row = current_row - 1
        data_range = f"B{data_start_row}:Y{data_end_row}"
        
        # Color scale: red (low) -> yellow (mid) -> light green -> green (high)
        color_scale = ColorScaleRule(
            start_type='num', start_value=0, start_color='F8696B',
            mid_type='num', mid_value=50, mid_color='FFEB84',
            end_type='num', end_value=100, end_color='63BE7B'
        )
        ws1.conditional_formatting.add(data_range, color_scale)
        
        # Add spacing between groups
        current_row += 1
    
    # Auto-adjust column widths
    ws1.column_dimensions["A"].width = 14
    for col in range(2, 26):
        ws1.column_dimensions[get_column_letter(col)].width = 6
    
    # Sheet 2: Served Incoming (sorted by total incoming calls - highest first)
    ws2 = wb.create_sheet(title="Обслужено Входящих")
    current_row = 1
    
    for group_name in sorted_groups_by_incoming:
        # Group name header
        ws2.cell(current_row, 1, group_name)
        ws2.cell(current_row, 1).font = Font(bold=True, size=12)
        ws2.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=25)
        ws2.cell(current_row, 1).alignment = Alignment(horizontal="center", vertical="center")
        ws2.cell(current_row, 1).border = thin_border
        current_row += 1
        
        # Header row with hours
        ws2.cell(current_row, 1, "День недели")
        ws2.cell(current_row, 1).font = Font(bold=True)
        ws2.cell(current_row, 1).alignment = Alignment(horizontal="center", vertical="center")
        ws2.cell(current_row, 1).border = thin_border
        
        for hour in range(24):
            ws2.cell(current_row, hour + 2, hour)
            ws2.cell(current_row, hour + 2).font = Font(bold=True)
            ws2.cell(current_row, hour + 2).alignment = Alignment(horizontal="center", vertical="center")
            ws2.cell(current_row, hour + 2).border = thin_border
        current_row += 1
        
        # Data rows
        data_start_row = current_row
        for weekday in weekday_names:
            ws2.cell(current_row, 1, weekday)
            ws2.cell(current_row, 1).font = Font(bold=True)
            ws2.cell(current_row, 1).border = thin_border
            
            for hour in range(24):
                value = groups_served_incoming[group_name].get((weekday, hour), 0)
                cell = ws2.cell(current_row, hour + 2, value)
                cell.number_format = '0'
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.border = thin_border
            current_row += 1
        
        # Apply conditional formatting (color scale) to data range
        data_end_row = current_row - 1
        data_range = f"B{data_start_row}:Y{data_end_row}"
        
        # Color scale for served incoming: white (low) -> green (high)
        color_scale = ColorScaleRule(
            start_type='min', start_color='FFFFFF',
            end_type='max', end_color='63BE7B'
        )
        ws2.conditional_formatting.add(data_range, color_scale)
        
        # Add spacing between groups
        current_row += 1
    
    # Auto-adjust column widths
    ws2.column_dimensions["A"].width = 14
    for col in range(2, 26):
        ws2.column_dimensions[get_column_letter(col)].width = 6
    
    # Sheet 3: Summary (Total Income and Average Service Level) - Transposed by Branches
    ws3 = wb.create_sheet(title="Сводка")
    
    # Calculate total served_incoming and average service_level from raw data
    group_totals: dict[str, float] = {}
    group_service_levels: dict[str, list[float]] = {}
    
    for item in raw_items:
        # Try both "slujba_name" and "group_name" for compatibility
        group_name = item.get("slujba_name") or item.get("group_name")
        if not group_name:
            continue
        
        served_incoming = item.get("served_incoming", 0)
        missed_calls = item.get("missed_calls", 0)
        service_level = item.get("service_level_percent", 0)
        
        # Sum total incoming
        if group_name not in group_totals:
            group_totals[group_name] = 0
            group_service_levels[group_name] = []
        group_totals[group_name] += float(served_incoming) if isinstance(served_incoming, (int, float)) else 0
        
        # Collect service levels (exclude if both served_incoming and missed_calls are 0)
        if served_incoming != 0 or missed_calls != 0:
            if isinstance(service_level, (int, float)):
                group_service_levels[group_name].append(float(service_level))
    
    # Organize groups by branch and sort by total income (largest first)
    branch_groups: dict[str, list[tuple[str, float]]] = {}
    
    for branch_name in branches_config.keys():
        branch_groups[branch_name] = []
    
    # Add groups to their branches, sorted by total income (descending)
    for group_name, total_income in group_totals.items():
        branch_name = group_to_branch.get(group_name, "Other")
        if branch_name not in branch_groups:
            branch_groups[branch_name] = []
        branch_groups[branch_name].append((group_name, total_income))
    
    # Sort groups within each branch by total income (largest first)
    for branch_name in branch_groups:
        branch_groups[branch_name].sort(key=lambda x: x[1], reverse=True)
    
    # Sort branches by total income (largest first)
    branch_totals_for_sorting = {}
    for branch_name, groups in branch_groups.items():
        branch_totals_for_sorting[branch_name] = sum(income for _, income in groups)
    sorted_branches = sorted(branch_totals_for_sorting.keys(), key=lambda b: branch_totals_for_sorting[b], reverse=True)
    
    # Header row: Column A is "Group Name", Column B is "Total Income", Column C is "Average Service Level %", Column D is "Number of Agents", Column E is "Total Idle Duration"
    current_row = 1
    
    ws3.cell(current_row, 1, "Название Группы")
    ws3.cell(current_row, 1).font = Font(bold=True, size=12)
    ws3.cell(current_row, 1).alignment = Alignment(horizontal="center", vertical="center")
    ws3.cell(current_row, 1).border = thin_border
    
    ws3.cell(current_row, 2, "Общий Доход")
    ws3.cell(current_row, 2).font = Font(bold=True, size=12)
    ws3.cell(current_row, 2).alignment = Alignment(horizontal="center", vertical="center")
    ws3.cell(current_row, 2).border = thin_border
    
    ws3.cell(current_row, 3, "Средний Уровень Сервиса %")
    ws3.cell(current_row, 3).font = Font(bold=True, size=12)
    ws3.cell(current_row, 3).alignment = Alignment(horizontal="center", vertical="center")
    ws3.cell(current_row, 3).border = thin_border
    
    ws3.cell(current_row, 4, "Количество Агентов")
    ws3.cell(current_row, 4).font = Font(bold=True, size=12)
    ws3.cell(current_row, 4).alignment = Alignment(horizontal="center", vertical="center")
    ws3.cell(current_row, 4).border = thin_border
    
    ws3.cell(current_row, 5, "Общее Время Простоя")
    ws3.cell(current_row, 5).font = Font(bold=True, size=12)
    ws3.cell(current_row, 5).alignment = Alignment(horizontal="center", vertical="center")
    ws3.cell(current_row, 5).border = thin_border
    
    current_row += 1
    
    # Add data rows grouped by branch (sorted by total income)
    for branch_name in sorted_branches:
        # Get branch agent count and idle duration
        branch_agent_list = branch_agents.get(branch_name, []) if branch_agents else []
        branch_agent_count = len(branch_agent_list)
        branch_idle_seconds = sum(idle_secs for _, idle_secs in branch_agent_list)
        
        # Calculate branch totals for income and service level
        branch_total_income = 0.0
        branch_service_levels = []
        
        for group_name, total_income in branch_groups[branch_name]:
            branch_total_income += total_income
            levels = group_service_levels.get(group_name, [])
            branch_service_levels.extend(levels)
        
        branch_avg_service_level = sum(branch_service_levels) / len(branch_service_levels) if branch_service_levels else 0
        
        # Branch header
        ws3.cell(current_row, 1, branch_name)
        ws3.cell(current_row, 1).font = Font(bold=True, size=11, color="FFFFFF")
        ws3.cell(current_row, 1).fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        ws3.cell(current_row, 1).alignment = Alignment(horizontal="left", vertical="center")
        ws3.cell(current_row, 1).border = thin_border
        
        # Add branch total income in column 2
        ws3.cell(current_row, 2, branch_total_income)
        ws3.cell(current_row, 2).number_format = '# ##0'
        ws3.cell(current_row, 2).font = Font(bold=True, color="FFFFFF")
        ws3.cell(current_row, 2).fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        ws3.cell(current_row, 2).alignment = Alignment(horizontal="center", vertical="center")
        ws3.cell(current_row, 2).border = thin_border
        
        # Add branch average service level in column 3
        ws3.cell(current_row, 3, branch_avg_service_level)
        ws3.cell(current_row, 3).number_format = '0"%"'
        ws3.cell(current_row, 3).font = Font(bold=True, color="FFFFFF")
        ws3.cell(current_row, 3).fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        ws3.cell(current_row, 3).alignment = Alignment(horizontal="center", vertical="center")
        ws3.cell(current_row, 3).border = thin_border
        
        # Add branch-level totals in columns 4 and 5
        ws3.cell(current_row, 4, branch_agent_count)
        ws3.cell(current_row, 4).font = Font(bold=True, color="FFFFFF")
        ws3.cell(current_row, 4).fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        ws3.cell(current_row, 4).alignment = Alignment(horizontal="center", vertical="center")
        ws3.cell(current_row, 4).border = thin_border
        
        ws3.cell(current_row, 5, seconds_to_duration(branch_idle_seconds))
        ws3.cell(current_row, 5).font = Font(bold=True, color="FFFFFF")
        ws3.cell(current_row, 5).fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        ws3.cell(current_row, 5).alignment = Alignment(horizontal="center", vertical="center")
        ws3.cell(current_row, 5).border = thin_border
        
        current_row += 1
        
        # Groups in this branch
        for group_name, total_income in branch_groups[branch_name]:
            ws3.cell(current_row, 1, group_name)
            ws3.cell(current_row, 1).alignment = Alignment(horizontal="left", vertical="center")
            ws3.cell(current_row, 1).border = thin_border
            
            ws3.cell(current_row, 2, total_income)
            ws3.cell(current_row, 2).number_format = '# ##0'
            ws3.cell(current_row, 2).alignment = Alignment(horizontal="center", vertical="center")
            ws3.cell(current_row, 2).border = thin_border
            
            # Calculate average service level (excluding 0/0 cases)
            levels = group_service_levels.get(group_name, [])
            avg_level = sum(levels) / len(levels) if levels else 0
            ws3.cell(current_row, 3, avg_level)
            ws3.cell(current_row, 3).number_format = '0"%"'
            ws3.cell(current_row, 3).alignment = Alignment(horizontal="center", vertical="center")
            ws3.cell(current_row, 3).border = thin_border
            
            # Add empty cells for agent count and idle duration (these show only on branch header)
            ws3.cell(current_row, 4).border = thin_border
            ws3.cell(current_row, 5).border = thin_border
            
            current_row += 1
    
    # Add branch summary table starting at column G
    summary_row = 1
    
    # Headers for branch summary
    headers = ["Филиал", "Агентов", "Общий Доход", "Уровень Сервиса %", "Общее Время Простоя", "Среднее ежедневное время простоя на одного агента"]
    for col_idx, header in enumerate(headers, start=7):  # Column G is 7
        cell = ws3.cell(summary_row, col_idx, header)
        cell.font = Font(bold=True, size=11, color="FFFFFF")
        cell.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border
    
    summary_row += 1
    
    # Add branch data
    for branch_name in sorted_branches:
        # Get branch data
        branch_agent_list = branch_agents.get(branch_name, []) if branch_agents else []
        branch_agent_count = len(branch_agent_list)
        branch_idle_seconds = sum(idle_secs for _, idle_secs in branch_agent_list)
        avg_idle_per_agent = branch_idle_seconds / branch_agent_count if branch_agent_count > 0 else 0
        
        # Total income for branch
        branch_total_income = branch_totals_for_sorting[branch_name]
        
        # Average service level for branch
        all_branch_levels = []
        for group_name, _ in branch_groups[branch_name]:
            levels = group_service_levels.get(group_name, [])
            all_branch_levels.extend(levels)
        branch_avg_level = sum(all_branch_levels) / len(all_branch_levels) if all_branch_levels else 0
        
        # Branch name
        ws3.cell(summary_row, 7, branch_name)
        ws3.cell(summary_row, 7).alignment = Alignment(horizontal="left", vertical="center")
        ws3.cell(summary_row, 7).border = thin_border
        
        # Agent count
        ws3.cell(summary_row, 8, branch_agent_count)
        ws3.cell(summary_row, 8).alignment = Alignment(horizontal="center", vertical="center")
        ws3.cell(summary_row, 8).border = thin_border
        
        # Total income
        ws3.cell(summary_row, 9, branch_total_income)
        ws3.cell(summary_row, 9).number_format = '# ##0'
        ws3.cell(summary_row, 9).alignment = Alignment(horizontal="center", vertical="center")
        ws3.cell(summary_row, 9).border = thin_border
        
        # Average service level
        ws3.cell(summary_row, 10, branch_avg_level)
        ws3.cell(summary_row, 10).number_format = '0"%"'
        ws3.cell(summary_row, 10).alignment = Alignment(horizontal="center", vertical="center")
        ws3.cell(summary_row, 10).border = thin_border
        
        # Total idle time
        ws3.cell(summary_row, 11, seconds_to_duration(branch_idle_seconds))
        ws3.cell(summary_row, 11).alignment = Alignment(horizontal="center", vertical="center")
        ws3.cell(summary_row, 11).border = thin_border
        
        # Average idle time per agent per day (divide by 21 working days)
        avg_idle_per_agent_per_day = avg_idle_per_agent / 21 if avg_idle_per_agent > 0 else 0
        ws3.cell(summary_row, 12, seconds_to_duration(avg_idle_per_agent_per_day))
        ws3.cell(summary_row, 12).alignment = Alignment(horizontal="center", vertical="center")
        ws3.cell(summary_row, 12).border = thin_border
        
        summary_row += 1
    
    # Auto-adjust column widths
    ws3.column_dimensions["A"].width = 35
    ws3.column_dimensions["B"].width = 15
    ws3.column_dimensions["C"].width = 20
    ws3.column_dimensions["D"].width = 16
    ws3.column_dimensions["E"].width = 18
    ws3.column_dimensions["G"].width = 25
    ws3.column_dimensions["H"].width = 12
    ws3.column_dimensions["I"].width = 15
    ws3.column_dimensions["J"].width = 18
    ws3.column_dimensions["K"].width = 18
    ws3.column_dimensions["L"].width = 20
    
    # Sheet 4: Total Idle Time by Branch
    if branch_idle_total:
        ws4 = wb.create_sheet(title="Общее Простое Время")
        current_row = 1
        
        for branch_name in sorted(branches_config.keys()):
            # Skip if branch not in idle data
            if branch_name not in branch_idle_total:
                continue
            
            # Branch header with agent count
            agent_count = len(branch_agents.get(branch_name, [])) if branch_agents else 0
            branch_header = f"{branch_name} - {agent_count}"
            ws4.cell(current_row, 1, branch_header)
            ws4.cell(current_row, 1).font = Font(bold=True, size=12)
            ws4.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=25)
            ws4.cell(current_row, 1).alignment = Alignment(horizontal="center", vertical="center")
            ws4.cell(current_row, 1).border = thin_border
            current_row += 1
            
            # Header row with hours
            ws4.cell(current_row, 1, "День недели")
            ws4.cell(current_row, 1).font = Font(bold=True)
            ws4.cell(current_row, 1).alignment = Alignment(horizontal="center", vertical="center")
            ws4.cell(current_row, 1).border = thin_border
            
            for hour in range(24):
                ws4.cell(current_row, hour + 2, hour)
                ws4.cell(current_row, hour + 2).font = Font(bold=True)
                ws4.cell(current_row, hour + 2).alignment = Alignment(horizontal="center", vertical="center")
                ws4.cell(current_row, hour + 2).border = thin_border
            current_row += 1
            
            # Data rows
            data_start_row = current_row
            for weekday in weekday_names:
                ws4.cell(current_row, 1, weekday)
                ws4.cell(current_row, 1).font = Font(bold=True)
                ws4.cell(current_row, 1).border = thin_border
                
                for hour in range(24):
                    idle_seconds = branch_idle_total[branch_name].get((weekday, hour), 0)
                    # Convert seconds to Excel time format (fraction of a day)
                    excel_time_value = idle_seconds / 86400.0  # 86400 seconds in a day
                    cell = ws4.cell(current_row, hour + 2, excel_time_value)
                    cell.number_format = '[h]:mm'  # Display as hours:minutes
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                    cell.border = thin_border
                current_row += 1
            
            # Apply conditional formatting (green for low, red for high)
            data_end_row = current_row - 1
            data_range = f"B{data_start_row}:Y{data_end_row}"
            
            # Color scale: green (low/0) -> yellow (mid) -> red (high)
            color_scale = ColorScaleRule(
                start_type='num', start_value=0, start_color='63BE7B',
                mid_type='percentile', mid_value=50, mid_color='FFEB84',
                end_type='percentile', end_value=90, end_color='F8696B'
            )
            ws4.conditional_formatting.add(data_range, color_scale)
            
            # Add spacing between groups
            current_row += 1
        
        # Auto-adjust column widths
        ws4.column_dimensions["A"].width = 14
        for col in range(2, 26):
            ws4.column_dimensions[get_column_letter(col)].width = 9
    
    # Sheet 5: Average Idle Time per Agent by Branch
    if branch_idle_avg:
        ws5 = wb.create_sheet(title="Среднее Время Простоя на Агента")
        current_row = 1
        
        for branch_name in sorted(branches_config.keys()):
            # Skip if branch not in idle data
            if branch_name not in branch_idle_avg:
                continue
            
            # Branch header with agent count
            agent_count = len(branch_agents.get(branch_name, [])) if branch_agents else 0
            branch_header = f"{branch_name} - {agent_count}"
            ws5.cell(current_row, 1, branch_header)
            ws5.cell(current_row, 1).font = Font(bold=True, size=12)
            ws5.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=25)
            ws5.cell(current_row, 1).alignment = Alignment(horizontal="center", vertical="center")
            ws5.cell(current_row, 1).border = thin_border
            current_row += 1
            
            # Header row with hours
            ws5.cell(current_row, 1, "День недели")
            ws5.cell(current_row, 1).font = Font(bold=True)
            ws5.cell(current_row, 1).alignment = Alignment(horizontal="center", vertical="center")
            ws5.cell(current_row, 1).border = thin_border
            
            for hour in range(24):
                ws5.cell(current_row, hour + 2, hour)
                ws5.cell(current_row, hour + 2).font = Font(bold=True)
                ws5.cell(current_row, hour + 2).alignment = Alignment(horizontal="center", vertical="center")
                ws5.cell(current_row, hour + 2).border = thin_border
            current_row += 1
            
            # Data rows
            data_start_row = current_row
            for weekday in weekday_names:
                ws5.cell(current_row, 1, weekday)
                ws5.cell(current_row, 1).font = Font(bold=True)
                ws5.cell(current_row, 1).border = thin_border
                
                for hour in range(24):
                    idle_seconds = branch_idle_avg[branch_name].get((weekday, hour), 0.0)
                    # Convert seconds to Excel time format (fraction of a day)
                    excel_time_value = idle_seconds / 86400.0  # 86400 seconds in a day
                    cell = ws5.cell(current_row, hour + 2, excel_time_value)
                    cell.number_format = '[h]:mm'  # Display as hours:minutes
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                    cell.border = thin_border
                current_row += 1
            
            # Apply conditional formatting (green for low, red for high)
            data_end_row = current_row - 1
            data_range = f"B{data_start_row}:Y{data_end_row}"
            
            # Color scale: green (low/0) -> yellow (mid) -> red (high)
            color_scale = ColorScaleRule(
                start_type='num', start_value=0, start_color='63BE7B',
                mid_type='percentile', mid_value=50, mid_color='FFEB84',
                end_type='percentile', end_value=90, end_color='F8696B'
            )
            ws5.conditional_formatting.add(data_range, color_scale)
            
            # Add spacing between groups
            current_row += 1
        
        # Auto-adjust column widths
        ws5.column_dimensions["A"].width = 14
        for col in range(2, 26):
            ws5.column_dimensions[get_column_letter(col)].width = 9
    
    # Sheet 6: Agents List
    if agents_data and branch_agents:
        ws6 = wb.create_sheet(title="Агенты")
        
        # Create mapping from agent login to branch name
        agent_to_branch: dict[str, str] = {}
        for branch_name, agents in branch_agents.items():
            for login, _ in agents:
                agent_to_branch[login] = branch_name
        
        # Headers
        ws6.cell(1, 1, "Полное Имя")
        ws6.cell(1, 1).font = Font(bold=True, size=12, color="FFFFFF")
        ws6.cell(1, 1).fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        ws6.cell(1, 1).alignment = Alignment(horizontal="center", vertical="center")
        ws6.cell(1, 1).border = thin_border
        
        ws6.cell(1, 2, "Филиал")
        ws6.cell(1, 2).font = Font(bold=True, size=12, color="FFFFFF")
        ws6.cell(1, 2).fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        ws6.cell(1, 2).alignment = Alignment(horizontal="center", vertical="center")
        ws6.cell(1, 2).border = thin_border
        
        ws6.cell(1, 3, "Группы")
        ws6.cell(1, 3).font = Font(bold=True, size=12, color="FFFFFF")
        ws6.cell(1, 3).fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        ws6.cell(1, 3).alignment = Alignment(horizontal="center", vertical="center")
        ws6.cell(1, 3).border = thin_border
        
        # Get agents list and sort by branch, then by full name
        agents_list = agents_data.get("data", []) if isinstance(agents_data, dict) else []
        agent_rows = []
        
        for agent in agents_list:
            if not isinstance(agent, dict):
                continue
            
            login = agent.get("login", "")
            full_name = agent.get("FullName", "")
            group_skills = agent.get("GroupSkills", "")
            
            if login and full_name:
                branch_name = agent_to_branch.get(login, "Не назначен")
                agent_rows.append((full_name, branch_name, group_skills))
        
        # Sort by branch name, then by full name
        agent_rows.sort(key=lambda x: (x[1], x[0]))
        
        # Populate data rows
        current_row = 2
        for full_name, branch_name, group_skills in agent_rows:
            ws6.cell(current_row, 1, full_name)
            ws6.cell(current_row, 1).alignment = Alignment(horizontal="left", vertical="center")
            ws6.cell(current_row, 1).border = thin_border
            
            ws6.cell(current_row, 2, branch_name)
            ws6.cell(current_row, 2).alignment = Alignment(horizontal="center", vertical="center")
            ws6.cell(current_row, 2).border = thin_border
            
            ws6.cell(current_row, 3, group_skills)
            ws6.cell(current_row, 3).alignment = Alignment(horizontal="left", vertical="center")
            ws6.cell(current_row, 3).border = thin_border
            
            current_row += 1
        
        # Auto-adjust column widths
        ws6.column_dimensions["A"].width = 40
        ws6.column_dimensions["B"].width = 25
        ws6.column_dimensions["C"].width = 80
    
    wb.save(path)



def build_hourly_averages(items: list[dict]) -> list[dict]:
    sums: dict[tuple[str, int, int], dict[str, float]] = {}
    counts: dict[tuple[str, int, int], dict[str, int]] = {}
    duration_fields: set[str] = set()
    numeric_fields: set[str] = set()
    group_names: set[str] = set()
    
    weekday_names = ["Пн", "Вт", "Ср", "Чт", "Пт", "Сб", "Вс"]  # Russian abbreviations

    for item in items:
        # Try both "slujba_name" and "group_name" for compatibility
        name = item.get("slujba_name") or item.get("group_name")
        dt_value = item.get("stat_datetime")
        if not isinstance(name, str) or not isinstance(dt_value, str):
            continue
        group_names.add(name)
        stat_dt = parse_iso_datetime(dt_value)
        if stat_dt is None:
            continue
        weekday = stat_dt.weekday()
        hour = stat_dt.hour
        key = (name, weekday, hour)
        sums.setdefault(key, {})
        counts.setdefault(key, {})

        for field, value in item.items():
            if field in ("group_name", "stat_datetime") or value is None:
                continue
            if isinstance(value, (int, float)):
                numeric_fields.add(field)
                sums[key][field] = sums[key].get(field, 0.0) + float(value)
                counts[key][field] = counts[key].get(field, 0) + 1
            elif isinstance(value, str) and is_duration(value):
                duration_fields.add(field)
                sums[key][field] = sums[key].get(field, 0.0) + duration_to_seconds(value)
                counts[key][field] = counts[key].get(field, 0) + 1

    output: list[dict] = []
    numeric_fields_sorted = sorted(numeric_fields)
    duration_fields_sorted = sorted(duration_fields)

    for name in sorted(group_names):
        for weekday in range(7):
            for hour in range(24):
                key = (name, weekday, hour)
                field_sums = sums.get(key, {})
                field_counts = counts.get(key, {})
                row: dict[str, object] = {
                    "group_name": name,
                    "weekday": weekday_names[weekday],
                    "hour": hour
                }

                for field in numeric_fields_sorted:
                    count = field_counts.get(field, 0)
                    row[field] = field_sums.get(field, 0.0) / count if count else 0
                for field in duration_fields_sorted:
                    count = field_counts.get(field, 0)
                    if count:
                        avg_seconds = field_sums.get(field, 0.0) / count
                        row[field] = seconds_to_duration(avg_seconds)
                    else:
                        row[field] = "00:00:00"

                # Post-process service_level_percent: if both missed_calls and served_incoming are 0, set to "-"
                if row.get("missed_calls", 0) == 0 and row.get("served_incoming", 0) == 0:
                    row["service_level_percent"] = "-"

                output.append(row)

    return output


def main() -> None:
    base_url = os.getenv("AUTO_SOV_API_URL", "https://auto-sov.kontaktmarkazi.uz").strip()
    reports_base_url = os.getenv("REPORTS_API_URL", base_url).strip()
    endpoint = "/reports/PeriodReportBy-groupHourly"

    load_dotenv(Path(__file__).with_name(".env"))
    token = os.getenv("TOKEN_AUTH", "").strip()

    today = date.today()
    first_of_this_month = today.replace(day=1)
    last_of_prev_month = first_of_this_month - timedelta(days=1)
    first_of_prev_month = last_of_prev_month.replace(day=1)

    group_names_raw = os.getenv("GROUP_NAMES", "").strip()
    group_names = [name.strip() for name in group_names_raw.split(",") if name.strip()]

    payload = {
        "date_from": first_of_prev_month.isoformat(),
        "date_to": last_of_prev_month.isoformat(),
    }
    if group_names:
        payload["gruppa"] = group_names

    data = json.dumps(payload).encode("utf-8")
    headers = {
        "Content-Type": "application/json",
        "Accept": "application/json",
    }
    if token:
        headers["Authorization"] = f"Bearer {token}"

    request = urllib.request.Request(
        url=f"{reports_base_url}{endpoint}",
        data=data,
        headers=headers,
        method="POST",
    )

    output_path = Path(os.getenv("OUTPUT_JSON", "hourly_averages.json")).expanduser()
    excel_path = Path(os.getenv("OUTPUT_EXCEL", "hourly_averages.xlsx")).expanduser()
    raw_output_path = Path(os.getenv("RAW_OUTPUT_JSON", "raw_response.json")).expanduser()
    save_raw = os.getenv("SAVE_RAW_RESPONSE", "0").strip() in {"1", "true", "yes"}

    try:
        with urllib.request.urlopen(request, timeout=60) as response:
            body = response.read().decode("utf-8")
            print(f"Status: {response.status}")
            try:
                payload_data = json.loads(body)
                if save_raw:
                    write_json(raw_output_path, payload_data)
                items = extract_items(payload_data)
                # restrict to only groups belonging to the configured branch
                if ONLY_BRANCH_ID:
                    # rebuild branch -> groups mapping from config
                    branches_path = Path(os.getenv("BRANCHES_JSON", "branches.json")).expanduser()
                    cfg = load_branches(branches_path)
                    allowed: set[str] = set()
                    for name, groups in cfg.items():
                        if ONLY_BRANCH_ID in name:
                            if isinstance(groups, dict):
                                allowed.update(groups.keys())
                            elif isinstance(groups, list):
                                allowed.update(groups)
                            break
                    original_item_count = len(items)
                    items = [it for it in items if (it.get("group_name") or it.get("slujba_name", "")) in allowed]
                    print(f"Filtered payload items to {len(items)}/{original_item_count} groups for branch '{ONLY_BRANCH_ID}' (allowed {len(allowed)})")
                averages = build_hourly_averages(items)
                write_json(output_path, averages)
                
                # Fetch agent data for yesterday (for group skills)
                yesterday = date.today() - timedelta(days=1)
                agents_data = fetch_agent_data(yesterday)
                
                # Load branches config
                branches_path = Path(os.getenv("BRANCHES_JSON", "branches.json")).expanduser()
                branches_config = load_branches(branches_path)
                
                # Fetch monthly idle time data for all days of previous month
                monthly_idle_times = fetch_monthly_agent_idle_time(first_of_prev_month, last_of_prev_month)
                
                # Assign agents to branches using yesterday's group skills and monthly idle times
                branch_agents = assign_agents_to_branches(agents_data, branches_config, monthly_idle_times) if agents_data else {}
                
                # Fetch hourly idle time data for the entire month
                agent_hourly_idle = fetch_hourly_agent_idle_time(first_of_prev_month, last_of_prev_month)
                
                # Calculate number of days in the month for per-day averaging
                days_in_month = (last_of_prev_month - first_of_prev_month).days + 1
                
                # Count occurrences of each weekday in the month
                weekday_names_ru = ["Пн", "Вт", "Ср", "Чт", "Пт", "Сб", "Вс"]
                weekday_counts = {day: 0 for day in weekday_names_ru}
                current_date = first_of_prev_month
                while current_date <= last_of_prev_month:
                    weekday_ru = weekday_names_ru[current_date.weekday()]
                    weekday_counts[weekday_ru] += 1
                    current_date += timedelta(days=1)
                
                # Calculate branch idle times (total and average per day per agent)
                branch_idle_total, branch_idle_avg = calculate_branch_idle_times(branch_agents, agent_hourly_idle, branches_config, agents_data, days_in_month, weekday_counts) if agents_data else ({}, {})
                
                write_excel(excel_path, averages, items, branch_agents, branch_idle_total, branch_idle_avg, agents_data)
            except json.JSONDecodeError:
                print(body)
    except urllib.error.HTTPError as exc:
        body = exc.read().decode("utf-8") if exc.fp else ""
        print(f"HTTP error: {exc.code}")
        print(body)
    except urllib.error.URLError as exc:
        print(f"Request failed: {exc.reason}")


if __name__ == "__main__":
    main()

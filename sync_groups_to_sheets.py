"""
Fetch groups and services from the API and sync them to Google Sheets.
Uses the new endpoints:
- GET /crud/GetListOfGroups - Get all groups
- GET /crud/services - Get all services
- GET /reports/services/{slujba_name}/groups - Get groups assigned to each service
- POST /reports/PeriodReportBy-groupHourly - Get incoming calls per group
"""
import json
import math
import os
import urllib.error
import urllib.parse
import urllib.request
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import date, datetime, timedelta
from pathlib import Path

import gspread
import pulp
from google.oauth2.service_account import Credentials

# configuration constants for simplified operation
ONLY_BRANCH_ID = "1242"  # limit processing to groups/branches containing this substring



def load_dotenv(path: Path) -> None:
    """Load environment variables from .env file."""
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


def load_branches(path: Path) -> dict:
    """Load branch configuration from JSON file."""
    if not path.exists():
        return {}
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except (json.JSONDecodeError, IOError):
        return {}


def parse_iso_datetime(value: str) -> datetime | None:
    """Parse ISO-8601 datetime strings safely."""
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
    if len(parts) not in (2, 3):
        return False
    try:
        for part in parts:
            int(part)
        return True
    except ValueError:
        return False


def duration_to_seconds(value: str) -> int:
    parts = [int(part) for part in value.split(":")]
    if len(parts) == 2:
        hours, minutes = parts
        seconds = 0
    elif len(parts) == 3:
        hours, minutes, seconds = parts
    else:
        raise ValueError("Unsupported duration format")
    return hours * 3600 + minutes * 60 + seconds


def load_cached_hourly_data(cache_path: Path) -> tuple[
    dict[str, float],
    dict[str, dict[tuple[str, int], float]],
    dict[str, dict[tuple[str, int], tuple[float, float]]],
]:
    """Load hourly data from cached hourly_averages.json output."""
    if not cache_path.exists():
        return {}, {}, {}

    try:
        raw = json.loads(cache_path.read_text(encoding="utf-8"))
    except (json.JSONDecodeError, OSError):
        return {}, {}, {}

    if not isinstance(raw, list):
        return {}, {}, {}

    group_incoming_calls: dict[str, float] = {}
    hourly_incoming: dict[str, dict[tuple[str, int], float]] = {}
    hourly_stats: dict[str, dict[tuple[str, int], tuple[float, float]]] = {}

    for item in raw:
        if not isinstance(item, dict):
            continue
        group_name = item.get("group_name") or item.get("slujba_name")
        weekday = item.get("weekday")
        hour = item.get("hour")
        served_incoming = item.get("served_incoming", 0)
        avg_call_duration = item.get("avg_call_duration", "00:00")

        if not isinstance(group_name, str) or not isinstance(weekday, str) or not isinstance(hour, int):
            continue
        if not isinstance(served_incoming, (int, float)):
            served_incoming = 0.0

        aht_seconds = 0.0
        if isinstance(avg_call_duration, (int, float)):
            aht_seconds = float(avg_call_duration)
        elif isinstance(avg_call_duration, str) and is_duration(avg_call_duration):
            try:
                aht_seconds = float(duration_to_seconds(avg_call_duration))
            except ValueError:
                aht_seconds = 0.0

        group_incoming_calls[group_name] = group_incoming_calls.get(group_name, 0.0) + float(served_incoming)
        hourly_incoming.setdefault(group_name, {})[(weekday, hour)] = float(served_incoming)
        hourly_stats.setdefault(group_name, {})[(weekday, hour)] = (float(served_incoming), aht_seconds)

    return group_incoming_calls, hourly_incoming, hourly_stats


def erlang_c(traffic: float, agents: int) -> float:
    if agents <= 0:
        return 1.0
    if traffic <= 0:
        return 0.0
    if agents <= traffic:
        return 1.0

    term = 1.0
    summation = 1.0
    for k in range(1, agents):
        term *= traffic / k
        summation += term

    term *= traffic / agents
    numerator = term * (agents / (agents - traffic))
    denominator = summation + numerator
    return numerator / denominator


def required_agents(
    calls_per_hour: float,
    aht_seconds: float,
    sla_target: float = 0.8,
    answer_time_seconds: int = 20,
) -> int:
    if calls_per_hour <= 0 or aht_seconds <= 0:
        return 0

    traffic = calls_per_hour * (aht_seconds / 3600.0)
    min_agents = max(1, int(traffic + 0.9999))

    for agents in range(min_agents, min_agents + 200):
        pw = erlang_c(traffic, agents)
        service_level = 1.0 - pw * pow(2.718281828, -(agents - traffic) * (answer_time_seconds / aht_seconds))
        if service_level >= sla_target:
            return agents

    return min_agents + 200


def build_weekly_schedule(
    demand: dict[str, dict[tuple[str, int], int]],
) -> tuple[dict[str, list[dict[str, str]]], dict[str, dict[tuple[str, int], int]]]:
    """Build weekly schedules per branch using ILP shift assignment.
    Returns (schedules, coverage) where coverage shows actual agent counts per hour."""
    days = ["Пн", "Вт", "Ср", "Чт", "Пт", "Сб", "Вс"]
    shift_length = 9
    shift_starts = [6, 7, 8, 9, 11, 13, 15, 17]
    shift_order = {start: index for index, start in enumerate(shift_starts)}

    def format_shift(start: int) -> str:
        end = start + shift_length
        if end == 24:
            end_text = "24"
        elif end > 24:
            end_text = f"{end - 24:02d}"
        else:
            end_text = f"{end:02d}"
        return f"{start:02d}-{end_text}"

    results: dict[str, list[dict[str, str]]] = {}
    coverage: dict[str, dict[tuple[str, int], int]] = {}

    for branch_name, table in demand.items():
        # Build demand matrix by day/hour
        demand_matrix = {day: [0] * 24 for day in days}
        for day in days:
            for hour in range(24):
                if 2 <= hour <= 6:
                    demand_matrix[day][hour] = 0
                else:
                    demand_matrix[day][hour] = int(table.get((day, hour), 0))

        # ILP model
        safe_name = branch_name.replace(" ", "_")
        prob = pulp.LpProblem(f"Schedule_{safe_name}", pulp.LpMinimize)
        x = pulp.LpVariable.dicts(
            "Shift",
            ((s, d) for s in shift_starts for d in days),
            lowBound=0,
            cat=pulp.LpInteger,
        )

        # Objective: minimize total shifts (proxy for overstaffing)
        prob += pulp.lpSum(x[s, d] for s in shift_starts for d in days)

        # Coverage constraints (handle shifts that wrap past midnight)
        cover_map: dict[tuple[str, int], list[tuple[int, str]]] = {}
        for day_index, day in enumerate(days):
            for hour in range(24):
                cover_map[(day, hour)] = []

        for day_index, day in enumerate(days):
            for s in shift_starts:
                for offset in range(shift_length):
                    hour_total = s + offset
                    next_day_index = (day_index + (hour_total // 24)) % len(days)
                    hour = hour_total % 24
                    cover_map[(days[next_day_index], hour)].append((s, day))

        for d in days:
            for h in range(24):
                covering = cover_map[(d, h)]
                prob += pulp.lpSum(x[s, day] for s, day in covering) >= demand_matrix[d][h]

        prob.solve(pulp.PULP_CBC_CMD(msg=False))

        # Expand shifts into assignments
        assignments: list[tuple[str, int]] = []
        for d in days:
            for s in shift_starts:
                count = int(pulp.value(x[s, d]) or 0)
                for _ in range(count):
                    assignments.append((d, s))

        # Ensure total shifts is a multiple of 5 (each agent works 5 days)
        total_shifts = len(assignments)
        remainder = total_shifts % 5
        if remainder:
            add_count = 5 - remainder
            assignment_counts: dict[tuple[str, int], int] = {}
            for d, s in assignments:
                assignment_counts[(d, s)] = assignment_counts.get((d, s), 0) + 1
            most_common = sorted(
                assignment_counts.items(),
                key=lambda item: (-item[1], shift_order.get(item[0][1], 999), item[0][0]),
            )
            if not most_common:
                most_common = [((days[0], shift_starts[0]), 0)]
            for i in range(add_count):
                day, start = most_common[i % len(most_common)][0]
                assignments.append((day, start))

        # Determine agent count and assign shifts (exactly 5 days per agent)
        total_shifts = len(assignments)
        agent_count = max(1, total_shifts // 5)
        agents = [
            {"name": f"Agent {i + 1}", "days": {}, "base_shift": None}
            for i in range(agent_count)
        ]

        # Group assignments by day and shift
        assignments_by_day: dict[str, list[int]] = {day: [] for day in days}
        for day, start in assignments:
            assignments_by_day[day].append(start)
        for day in days:
            assignments_by_day[day].sort(key=lambda s: shift_order.get(s, 999))

        for agent in agents:
            # Pick base shift from earliest available assignment
            base_shift = None
            for day in days:
                if assignments_by_day[day]:
                    base_shift = assignments_by_day[day].pop(0)
                    agent["days"][day] = format_shift(base_shift)
                    break
            if base_shift is None:
                base_shift = shift_starts[0]
            agent["base_shift"] = base_shift

            # Fill remaining days up to 5
            for day in days:
                if len(agent["days"]) >= 5:
                    break
                if day in agent["days"]:
                    continue
                candidates = [
                    s for s in assignments_by_day[day]
                    if abs(s - base_shift) <= 1
                ]
                if candidates:
                    start = candidates[0]
                    assignments_by_day[day].remove(start)
                    agent["days"][day] = format_shift(start)

            # If still short, add filler shifts within +/-1 of base
            for day in days:
                if len(agent["days"]) >= 5:
                    break
                if day in agent["days"]:
                    continue
                fallback_start = min(
                    shift_starts,
                    key=lambda s: (abs(s - base_shift), shift_order.get(s, 999)),
                )
                if abs(fallback_start - base_shift) <= 1:
                    agent["days"][day] = format_shift(fallback_start)

        schedules: list[dict[str, str]] = []
        agents.sort(key=lambda a: shift_order.get(a["base_shift"], 999))
        for agent in agents:
            row = {"Agent": agent["name"]}
            for day in days:
                row[day] = agent["days"].get(day, "")
            schedules.append(row)

        results[branch_name] = schedules

        # Calculate actual coverage from schedules
        coverage[branch_name] = {}
        for day in days:
            for hour in range(24):
                coverage[branch_name][(day, hour)] = 0

        for agent in agents:
            for day, shift_str in agent["days"].items():
                if not shift_str:
                    continue
                # Parse shift string like "06-15"
                parts = shift_str.split("-")
                if len(parts) == 2:
                    start_hour = int(parts[0])
                    day_index = days.index(day)
                    for offset in range(shift_length):
                        hour_total = start_hour + offset
                        next_day_index = (day_index + (hour_total // 24)) % len(days)
                        hour = hour_total % 24
                        coverage[branch_name][(days[next_day_index], hour)] += 1

    return results, coverage


def make_api_request(url: str, token: str) -> dict | list | None:
    """Make a GET request to the API."""
    headers = {
        "Content-Type": "application/json",
        "Accept": "application/json",
    }
    if token:
        headers["Authorization"] = f"Bearer {token}"
    
    request = urllib.request.Request(
        url=url,
        headers=headers,
        method="GET",
    )
    
    try:
        with urllib.request.urlopen(request, timeout=60) as response:
            body = response.read().decode("utf-8")
            if not body or body.strip() == "":
                # upstream service sometimes returns empty page
                print(f"WARNING: Empty response from {url}")
                return None
            try:
                return json.loads(body)
            except json.JSONDecodeError:
                print(f"ERROR: Invalid JSON from {url}")
                print(f"Response preview: {body[:200]}")
                return None
    except Exception as exc:
        # catch anything (timeout, ssl, keyboard interrupt, etc.) and log briefly
        print(f"Request to {url} failed: {exc}")
        return None


def fetch_all_groups(base_url: str, token: str) -> list[str]:
    """Fetch all groups from /crud/GetListOfGroups."""
    url = f"{base_url}/crud/GetListOfGroups"
    print(f"Fetching all groups from {url}...")
    
    response = make_api_request(url, token)
    if not response:
        print("ERROR: Failed to fetch groups. Check API endpoint and token.")
        return []
    
    # Extract group names
    groups = []
    if isinstance(response, list):
        for item in response:
            if isinstance(item, str):
                groups.append(item)
            elif isinstance(item, dict):
                # Try common field names for group name
                group_name = item.get("name") or item.get("group_name") or item.get("slujba_name") or str(item)
                if group_name:
                    groups.append(group_name)
    elif isinstance(response, dict) and "data" in response:
        for item in response["data"]:
            if isinstance(item, str):
                groups.append(item)
            elif isinstance(item, dict):
                group_name = item.get("name") or item.get("group_name") or item.get("slujba_name") or str(item)
                if group_name:
                    groups.append(group_name)
    
    print(f"Found {len(groups)} groups")
    return sorted(list(set(groups)))  # Remove duplicates and sort


def fetch_all_services(base_url: str, token: str) -> list[str]:
    """Fetch all services from /crud/services."""
    url = f"{base_url}/crud/services"
    print(f"Fetching all services from {url}...")
    
    response = make_api_request(url, token)
    if not response:
        return []
    
    # Extract service names
    services = []
    if isinstance(response, list):
        for item in response:
            if isinstance(item, str):
                services.append(item)
            elif isinstance(item, dict):
                service_name = item.get("name") or item.get("service_name") or str(item)
                if service_name:
                    services.append(service_name)
    elif isinstance(response, dict) and "data" in response:
        for item in response["data"]:
            if isinstance(item, str):
                services.append(item)
            elif isinstance(item, dict):
                service_name = item.get("name") or item.get("service_name") or str(item)
                if service_name:
                    services.append(service_name)
    
    print(f"Found {len(services)} services")
    return sorted(list(set(services)))  # Remove duplicates and sort


def fetch_service_groups(base_url: str, token: str, service_name: str) -> list[str]:
    """Fetch groups assigned to a specific service from /reports/services/{slujba_name}/groups."""
    # URL encode the service name to handle non-ASCII characters
    encoded_service = urllib.parse.quote(service_name, safe='')
    url = f"{base_url}/reports/services/{encoded_service}/groups"
    
    response = make_api_request(url, token)
    if not response:
        return []
    
    # Extract group names
    groups = []
    if isinstance(response, list):
        for item in response:
            if isinstance(item, str):
                groups.append(item)
            elif isinstance(item, dict):
                group_name = item.get("name") or item.get("group_name") or item.get("slujba_name") or str(item)
                if group_name:
                    groups.append(group_name)
    elif isinstance(response, dict) and "data" in response:
        for item in response["data"]:
            if isinstance(item, str):
                groups.append(item)
            elif isinstance(item, dict):
                group_name = item.get("name") or item.get("group_name") or item.get("slujba_name") or str(item)
                if group_name:
                    groups.append(group_name)
    
    return sorted(list(set(groups)))  # Remove duplicates and sort


def build_hourly_incoming(items: list[dict]) -> dict[str, dict[tuple[str, int], float]]:
    """Build average incoming calls per weekday/hour for each group."""
    weekday_names = ["Пн", "Вт", "Ср", "Чт", "Пт", "Сб", "Вс"]
    sums: dict[tuple[str, int, int], float] = {}
    counts: dict[tuple[str, int, int], int] = {}
    groups: set[str] = set()

    for item in items:
        if not isinstance(item, dict):
            continue
        group_name = item.get("slujba_name") or item.get("group_name")
        stat_datetime = item.get("stat_datetime")
        if not isinstance(group_name, str) or not isinstance(stat_datetime, str):
            continue
        dt = parse_iso_datetime(stat_datetime)
        if dt is None:
            continue
        served_incoming = item.get("served_incoming", 0)
        if not isinstance(served_incoming, (int, float)):
            continue
        weekday = dt.weekday()
        hour = dt.hour
        key = (group_name, weekday, hour)
        sums[key] = sums.get(key, 0.0) + float(served_incoming)
        counts[key] = counts.get(key, 0) + 1
        groups.add(group_name)

    result: dict[str, dict[tuple[str, int], float]] = {}
    for group_name in groups:
        result[group_name] = {}
        for weekday in range(7):
            for hour in range(24):
                key = (group_name, weekday, hour)
                count = counts.get(key, 0)
                value = sums.get(key, 0.0) / count if count else 0.0
                result[group_name][(weekday_names[weekday], hour)] = value

    return result


def build_hourly_stats(
    items: list[dict],
) -> dict[str, dict[tuple[str, int], tuple[float, float]]]:
    """Build hourly stats per group: (calls, avg_aht_seconds)."""
    weekday_names = ["Пн", "Вт", "Ср", "Чт", "Пт", "Сб", "Вс"]
    call_sums: dict[tuple[str, int, int], float] = {}
    aht_sums: dict[tuple[str, int, int], float] = {}
    groups: set[str] = set()

    def aht_seconds_from_item(item: dict) -> float:
        value = item.get("avg_call_duration")
        if isinstance(value, (int, float)):
            return float(value)
        if isinstance(value, str) and is_duration(value):
            return float(duration_to_seconds(value))
        return 0.0

    for item in items:
        if not isinstance(item, dict):
            continue
        group_name = item.get("slujba_name") or item.get("group_name")
        stat_datetime = item.get("stat_datetime")
        if not isinstance(group_name, str) or not isinstance(stat_datetime, str):
            continue
        dt = parse_iso_datetime(stat_datetime)
        if dt is None:
            continue
        calls = item.get("served_incoming", 0)
        if not isinstance(calls, (int, float)):
            continue
        aht_seconds = aht_seconds_from_item(item)
        if aht_seconds <= 0:
            continue
        weekday = dt.weekday()
        hour = dt.hour
        key = (group_name, weekday, hour)
        call_sums[key] = call_sums.get(key, 0.0) + float(calls)
        aht_sums[key] = aht_sums.get(key, 0.0) + float(calls) * aht_seconds
        groups.add(group_name)

    result: dict[str, dict[tuple[str, int], tuple[float, float]]] = {}
    for group_name in groups:
        result[group_name] = {}
        for weekday in range(7):
            for hour in range(24):
                key = (group_name, weekday, hour)
                total_calls = call_sums.get(key, 0.0)
                weighted_aht = aht_sums.get(key, 0.0)
                avg_aht = weighted_aht / total_calls if total_calls else 0.0
                result[group_name][(weekday_names[weekday], hour)] = (total_calls, avg_aht)

    return result


def fetch_incoming_calls_data(
    base_url: str,
    token: str,
) -> tuple[
    dict[str, float],
    dict[str, dict[tuple[str, int], float]],
    dict[str, dict[tuple[str, int], tuple[float, float]]],
]:
    """Fetch total incoming calls and hourly averages for each group (last month)."""
    today = date.today()
    first_of_this_month = today.replace(day=1)
    last_of_prev_month = first_of_this_month - timedelta(days=1)
    first_of_prev_month = last_of_prev_month.replace(day=1)
    
    payload = {
        "date_from": first_of_prev_month.isoformat(),
        "date_to": last_of_prev_month.isoformat(),
    }
    
    data = json.dumps(payload).encode("utf-8")
    headers = {
        "Content-Type": "application/json",
        "Accept": "application/json",
    }
    if token:
        headers["Authorization"] = f"Bearer {token}"
    
    endpoints = [
        "/reports/PeriodReportBy-groupHourly",
        "/api/reports/PeriodReportBy-groupHourly",
    ]

    last_error: str | None = None
    for endpoint in endpoints:
        request = urllib.request.Request(
            url=f"{base_url}{endpoint}",
            data=data,
            headers=headers,
            method="POST",
        )

        print(f"Fetching incoming calls data from {base_url}{endpoint}...")

        group_incoming_calls: dict[str, float] = {}
        hourly_incoming: dict[str, dict[tuple[str, int], float]] = {}
        hourly_stats: dict[str, dict[tuple[str, int], tuple[float, float]]] = {}

        try:
            with urllib.request.urlopen(request, timeout=60) as response:
                body = response.read().decode("utf-8")
                if not body or not body.strip():
                    last_error = "Empty response"
                    continue

                try:
                    payload_data = json.loads(body)
                except json.JSONDecodeError:
                    last_error = f"Invalid JSON. Preview: {body[:200]}"
                    continue

                # Extract items from response
                items = []
                if isinstance(payload_data, list):
                    items = payload_data
                elif isinstance(payload_data, dict):
                    for key in ("rows", "data", "items", "result"):
                        if key in payload_data:
                            value = payload_data[key]
                            if isinstance(value, list):
                                items = value
                                break

                # Sum incoming calls by group
                for item in items:
                    if isinstance(item, dict):
                        group_name = item.get("slujba_name") or item.get("group_name")
                        served_incoming = item.get("served_incoming", 0)

                        if group_name and isinstance(served_incoming, (int, float)):
                            group_incoming_calls[group_name] = group_incoming_calls.get(group_name, 0) + served_incoming

                hourly_incoming = build_hourly_incoming(items)
                hourly_stats = build_hourly_stats(items)

                print(f"Found incoming calls data for {len(group_incoming_calls)} groups")
                return group_incoming_calls, hourly_incoming, hourly_stats

        except urllib.error.HTTPError as exc:
            body = exc.read().decode("utf-8") if exc.fp else ""
            last_error = f"HTTP {exc.code}: {body[:200]}"
            continue
        except urllib.error.URLError as exc:
            last_error = f"Request failed: {exc.reason}"
            continue

    print("ERROR: Failed to fetch incoming calls data from all known endpoints")
    if last_error:
        print(f"Last error: {last_error}")

    cache_file = Path(os.getenv("OUTPUT_JSON", "hourly_averages.json")).expanduser()
    cached_calls, cached_hourly_incoming, cached_hourly_stats = load_cached_hourly_data(cache_file)
    if cached_calls:
        print(f"Using cached hourly data from {cache_file}")
        print(f"Found incoming calls data for {len(cached_calls)} groups (cache)")
        return cached_calls, cached_hourly_incoming, cached_hourly_stats

    return {}, {}, {}


def fetch_groups_and_services(
    base_url: str,
    token: str,
    branches_config: dict,
) -> tuple[
    list[dict],
    dict[str, dict[tuple[str, int], float]],
    dict[str, dict[tuple[str, int], tuple[float, float]]],
    dict[str, dict[tuple[str, int], int]],
]:
    """
    Fetch all groups and their assigned services, branches, and incoming calls.
    Returns list of dicts and hourly inbound mapping for spreadsheet output.
    """
    print("\n=== Fetching Groups, Services, and Incoming Calls ===\n")
    reports_base_url = os.getenv("REPORTS_API_URL", base_url).strip()
    
    # Create mapping of group -> branch from branches config
    group_branch_map: dict[str, str] = {}
    for branch_name, groups in branches_config.items():
        if isinstance(groups, dict):
            # Format: {"GroupName": {...}, "GroupName2": {...}}
            for group_name in groups.keys():
                group_branch_map[group_name] = branch_name
        elif isinstance(groups, list):
            # Format: ["GroupName1", "GroupName2", ...]
            for group_name in groups:
                group_branch_map[group_name] = branch_name
    
    # Fetch incoming calls data first (this endpoint works)
    print("Fetching incoming calls data to extract groups...")
    group_incoming_calls, hourly_incoming, hourly_stats = fetch_incoming_calls_data(reports_base_url, token)
    
    if not group_incoming_calls:
        print("No incoming calls data found")
        return [], {}, {}
    
    # Extract all unique groups from incoming calls data
    all_groups = sorted(list(group_incoming_calls.keys()))
    
    # Get all services (may also be unavailable, so wrap in try)
    all_services = fetch_all_services(base_url, token)
    
    # Create mapping of group -> service
    group_service_map: dict[str, str] = {}
    
    # For each service, fetch its assigned groups (parallelized)
    if all_services:
        print(f"\nFetching assigned groups for {len(all_services)} services...\n")
        max_workers = min(10, max(1, len(all_services)))
        with ThreadPoolExecutor(max_workers=max_workers) as executor:
            futures = {
                executor.submit(fetch_service_groups, base_url, token, service): service
                for service in all_services
            }
            completed = 0
            for future in as_completed(futures):
                service = futures[future]
                completed += 1
                print(f"  [{completed}/{len(all_services)}] {service}", end="\r")
                service_groups = future.result()
                for group in service_groups:
                    group_service_map[group] = service
        print(" " * 100 + "\r", end="")  # Clear line
    
    # Fetch incoming calls for each group
    print()
    group_incoming_calls, hourly_incoming, hourly_stats = fetch_incoming_calls_data(reports_base_url, token)
    
    # Build result: for each group, include its branch, service, and incoming calls
    result = []
    for group in all_groups:
        result.append({
            "group": group,
            "branch": group_branch_map.get(group, ""),  # Empty string if no branch assigned
            "service": group_service_map.get(group, ""),  # Empty string if no service assigned
            "incoming_calls": int(group_incoming_calls.get(group, 0)),  # Total incoming calls
            "category": "",
        })

    incoming_values = sorted(item["incoming_calls"] for item in result)
    if incoming_values:
        if incoming_values[-1] == 0:
            thresholds = (0, 0, 0)
        else:
            def percentile(values: list[int], p: float) -> int:
                index = int(p * (len(values) - 1))
                return values[index]

            thresholds = (
                percentile(incoming_values, 0.10),
                percentile(incoming_values, 0.40),
                percentile(incoming_values, 0.80),
            )

        dead_max, small_max, middle_max = thresholds
        for item in result:
            calls = item["incoming_calls"]
            if calls <= dead_max:
                item["category"] = "Dead"
            elif calls <= small_max:
                item["category"] = "Small"
            elif calls <= middle_max:
                item["category"] = "Middle"
            else:
                item["category"] = "Gigants"
    
    print(f"\nTotal groups: {len(result)}")
    print(f"Groups with branch: {len([r for r in result if r['branch']])}")
    print(f"Groups with service: {len([r for r in result if r['service']])}")
    print(f"Groups with incoming calls: {len([r for r in result if r['incoming_calls'] > 0])}")
    print(f"Total incoming calls (all groups): {sum([r['incoming_calls'] for r in result])}\n")

    # Build staffing table per branch using demand minutes
    branch_staffing: dict[str, dict[tuple[str, int], int]] = {}
    weekday_names = ["Пн", "Вт", "Ср", "Чт", "Пт", "Сб", "Вс"]
    branch_groups: dict[str, list[str]] = {}
    for branch_name, groups in branches_config.items():
        if isinstance(groups, dict):
            branch_groups[branch_name] = list(groups.keys())
        elif isinstance(groups, list):
            branch_groups[branch_name] = list(groups)

    for branch_name, group_list in branch_groups.items():
        branch_staffing[branch_name] = {}
        for weekday in weekday_names:
            for hour in range(24):
                # calculate demand minutes for this branch/hour
                branch_minutes = 0.0
                for group in group_list:
                    stats = hourly_stats.get(group, {})
                    calls, aht = stats.get((weekday, hour), (0.0, 0.0))
                    # aht is in seconds
                    branch_minutes += calls * (aht / 60.0)
                # one agent can handle 50 minutes per hour
                agents_needed = math.ceil(branch_minutes / 50.0) if branch_minutes > 0 else 0
                branch_staffing[branch_name][(weekday, hour)] = agents_needed

    return result, hourly_incoming, hourly_stats, branch_staffing


def write_to_google_sheets(
    sheet_id: str,
    items: list[dict],
    service_account_json: str,
    hourly_incoming: dict[str, dict[tuple[str, int], float]],
    hourly_stats: dict[str, dict[tuple[str, int], tuple[float, float]]],
    branch_staffing: dict[str, dict[tuple[str, int], int]],
    weekly_schedules: dict[str, list[dict[str, str]]],
    coverage: dict[str, dict[tuple[str, int], int]],
) -> None:
    """Write groups, branches, services, and incoming calls to Google Sheets using batch updates."""
    try:
        # Parse service account JSON
        service_account_info = json.loads(service_account_json)
        
        # Authenticate with Google Sheets
        scopes = [
            "https://www.googleapis.com/auth/spreadsheets",
            "https://www.googleapis.com/auth/drive"
        ]
        creds = Credentials.from_service_account_info(
            service_account_info,
            scopes=scopes
        )
        client = gspread.authorize(creds)
        
        # Open the spreadsheet
        spreadsheet = client.open_by_key(sheet_id)
        
        # Get or create "Groups" worksheet
        try:
            worksheet = spreadsheet.worksheet("Groups")
            worksheet.clear()
        except gspread.exceptions.WorksheetNotFound:
            worksheet = spreadsheet.add_worksheet(title="Groups", rows=len(items) + 1, cols=5)
        
        # If requested, restrict output to the groups configured under the branch
        if ONLY_BRANCH_ID:
            # load branch config to determine allowed group names
            branches_path = Path(__file__).with_name("branches.json")
            cfg = load_branches(branches_path)
            allowed: set[str] = set()
            for name, groups in cfg.items():
                if ONLY_BRANCH_ID in name:
                    if isinstance(groups, dict):
                        allowed.update(groups.keys())
                    elif isinstance(groups, list):
                        allowed.update(groups)
                    break
            original_count = len(items)
            items = [it for it in items if it.get("group") in allowed]
            print(f"Filtered items for branch '{ONLY_BRANCH_ID}': {len(items)} of {original_count} remain (allowed {len(allowed)} groups)")
            hourly_incoming = {g: data for g, data in hourly_incoming.items() if g in allowed}
            hourly_stats = {g: data for g, data in hourly_stats.items() if g in allowed}
            # branch_staffing already limited earlier by branch name, keep as-is
            # weekly_schedules likewise; coverage too

        # Prepare data for batch update: [["Group Name", "Branch Name", "Service Name", "Incoming Calls"], ...]
        all_data = [["Group Name", "Branch Name", "Service Name", "Total Incoming Calls", "Category"]]
        for item in items:
            all_data.append([
                item["group"],
                item["branch"],
                item["service"],
                item["incoming_calls"],
                item["category"],
            ])
        
        # Use batch_update to write all data at once
        worksheet.update(all_data, range_name="A1")
        
        # Format header with batch format request
        worksheet.format("1:1", {
            "backgroundColor": {
                "red": 0.2,
                "green": 0.2,
                "blue": 0.2
            },
            "textFormat": {
                "foregroundColor": {
                    "red": 1,
                    "green": 1,
                    "blue": 1
                },
                "bold": True
            },
            "horizontalAlignment": "CENTER"
        })

        group_last_row = len(all_data)
        worksheet.format(
            f"A1:E{group_last_row}",
            {
                "horizontalAlignment": "CENTER",
                "verticalAlignment": "MIDDLE",
                "borders": {
                    "top": {"style": "SOLID"},
                    "bottom": {"style": "SOLID"},
                    "left": {"style": "SOLID"},
                    "right": {"style": "SOLID"},
                },
            },
        )

        spreadsheet.batch_update(
            {
                "requests": [
                    {
                        "autoResizeDimensions": {
                            "dimensions": {
                                "sheetId": worksheet.id,
                                "dimension": "COLUMNS",
                                "startIndex": 0,
                                "endIndex": 5,
                            }
                        }
                    }
                ]
            }
        )
        
        # Write hourly inbound tables
        weekday_names = ["Пн", "Вт", "Ср", "Чт", "Пт", "Сб", "Вс"]
        hourly_ws_title = "Hourly Inbound"
        try:
            hourly_ws = spreadsheet.worksheet(hourly_ws_title)
            hourly_ws.clear()
        except gspread.exceptions.WorksheetNotFound:
            # allocate a few extra columns in case layout changes, but 26 is enough
            hourly_ws = spreadsheet.add_worksheet(title=hourly_ws_title, rows=2000, cols=26)

        hourly_rows: list[list[object]] = []
        data_ranges: list[tuple[int, int]] = []
        row = 1
        for item in items:
            group_name = item["group"]
            # group title row
            hourly_rows.append([group_name])
            # header row: blank cell then hours 0..23
            header = [""] + list(range(24))
            hourly_rows.append(header)

            data_start = row + 2
            for weekday in weekday_names:
                values = [weekday]
                for hour in range(24):
                    # compute demand minutes from stats
                    calls_stat = 0.0
                    aht = 0.0
                    stats = hourly_stats.get(group_name, {})
                    calls_stat, aht = stats.get((weekday, hour), (0.0, 0.0))
                    demand_min = calls_stat * (aht / 60.0)
                    values.append(round(demand_min, 2))
                hourly_rows.append(values)
            data_end = data_start + 6
            data_ranges.append((data_start, data_end))

            # blank separator
            hourly_rows.append([""] * (25))
        hourly_ws.update(hourly_rows, range_name="A1")

        # Alignment and borders
        hourly_last_row = len(hourly_rows)
        # total columns = weekday + 24 hours = 25
        end_col = "Y"  # column Y corresponds to 25th column
        hourly_ws.format(
            f"A1:{end_col}{hourly_last_row}",
            {
                "horizontalAlignment": "CENTER",
                "verticalAlignment": "MIDDLE",
            },
        )
        hourly_ws.format(
            f"A1:{end_col}{hourly_last_row}",
            {
                "borders": {
                    "top": {"style": "SOLID"},
                    "bottom": {"style": "SOLID"},
                    "left": {"style": "SOLID"},
                    "right": {"style": "SOLID"},
                }
            },
        )

        # Conditional formatting for demand cells
        format_requests = []
        # each weekday block spans the 24 hour columns after weekday label
        for start_row, end_row in data_ranges:
            format_requests.append(
                {
                    "addConditionalFormatRule": {
                        "rule": {
                            "ranges": [
                                {
                                    "sheetId": hourly_ws.id,
                                    "startRowIndex": start_row - 1,
                                    "endRowIndex": end_row,
                                    "startColumnIndex": 1,
                                    "endColumnIndex": 25,
                                }
                            ],
                            "gradientRule": {
                                "minpoint": {
                                    "color": {"red": 1, "green": 1, "blue": 1},
                                    "type": "MIN",
                                },
                                "maxpoint": {
                                    "color": {"red": 0.39, "green": 0.75, "blue": 0.48},
                                    "type": "MAX",
                                },
                            },
                        },
                        "index": 0,
                    }
                }
            )

        # Auto-resize columns
        format_requests.append(
            {
                "autoResizeDimensions": {
                    "dimensions": {
                        "sheetId": hourly_ws.id,
                        "dimension": "COLUMNS",
                        "startIndex": 0,
                        "endIndex": 1 + 24*2 + 2,  # weekday + calls+minutes + Category/Service
                    }
                }
            }
        )

        # Apply formatting requests in one batch
        if format_requests:
            spreadsheet.batch_update({"requests": format_requests})

        # Staffing by branch tables
        staffing_ws_title = "Staffing by Branch"
        try:
            staffing_ws = spreadsheet.worksheet(staffing_ws_title)
            staffing_ws.clear()
        except gspread.exceptions.WorksheetNotFound:
            staffing_ws = spreadsheet.add_worksheet(title=staffing_ws_title, rows=2000, cols=25)

        staffing_rows: list[list[object]] = []
        for branch_name, table in branch_staffing.items():
            if ONLY_BRANCH_ID and ONLY_BRANCH_ID not in branch_name:
                continue
            staffing_rows.append([branch_name] + [""] * 24)
            staffing_rows.append(["День недели"] + list(range(24)))
            for weekday in weekday_names:
                row = [weekday]
                for hour in range(24):
                    row.append(table.get((weekday, hour), 0))
                staffing_rows.append(row)
            staffing_rows.append([""] * 25)

        if not staffing_rows:
            staffing_rows = [[""] * 25]

        staffing_ws.update(staffing_rows, range_name="A1")
        staffing_last_row = len(staffing_rows)
        staffing_ws.format(
            f"A1:Y{staffing_last_row}",
            {
                "horizontalAlignment": "CENTER",
                "verticalAlignment": "MIDDLE",
                "borders": {
                    "top": {"style": "SOLID"},
                    "bottom": {"style": "SOLID"},
                    "left": {"style": "SOLID"},
                    "right": {"style": "SOLID"},
                },
            },
        )
        spreadsheet.batch_update(
            {
                "requests": [
                    {
                        "autoResizeDimensions": {
                            "dimensions": {
                                "sheetId": staffing_ws.id,
                                "dimension": "COLUMNS",
                                "startIndex": 0,
                                "endIndex": 25,
                            }
                        }
                    }
                ]
            }
        )

        # ---------------------------------------------------------------------
        # NEW: branch service level report (hourly × day) for the previous month
        def load_branch_groups(branch_name: str) -> list[str]:
            """Return list of group names defined for `branch_name` in branches.json."""
            branches_path = Path(__file__).with_name("branches.json")
            cfg = load_branches(branches_path)
            groups: list[str] = []
            for name, grp in cfg.items():
                if branch_name == name:
                    if isinstance(grp, dict):
                        groups = list(grp.keys())
                    elif isinstance(grp, list):
                        groups = grp.copy()
                    break
            return groups

        def fetch_service_levels(
            csv_base_url: str,
            year: int,
            month: int,
        ) -> dict[str, dict[tuple[int, int], float]]:
            """
            Fetch per-group `fUnservedCallPercent` for each day/hour of the month.

            - Keys are `strName` values from the CSV API.
            - Values are dicts keyed by (day, hour) -> fUnservedCallPercent.
            """
            from calendar import monthrange

            group_levels: dict[str, dict[tuple[int, int], float]] = {}

            last_day = monthrange(year, month)[1]

            for day in range(1, last_day + 1):
                for hour in range(24):
                    url = (
                        f"{csv_base_url}/csv-to-json/grday_by?start_column=0&column_limit=20"
                        f"&year={year}&month={month:02d}&day={day:02d}&hour={hour}"
                    )
                    resp = make_api_request(url, token="")

                    # Normalize response into a list of records
                    records: list[dict] = []
                    if isinstance(resp, list):
                        records = [r for r in resp if isinstance(r, dict)]
                    elif isinstance(resp, dict):
                        data = resp.get("data")
                        if isinstance(data, list):
                            records = [r for r in data if isinstance(r, dict)]
                        else:
                            records = [resp]

                    for rec in records:
                        name = rec.get("strName", "")
                        if not name:
                            continue
                        try:
                            unserved = float(rec.get("fUnservedCallPercent", 0) or 0)
                        except (ValueError, TypeError):
                            continue

                        group_levels.setdefault(name, {})[(day, hour)] = unserved

            return group_levels

        # determine base URLs for APIs
        base_url = os.getenv("AUTO_SOV_API_URL", "https://auto-sov.kontaktmarkazi.uz").strip()
        token = os.getenv("TOKEN_AUTH", "").strip()
        csv_base_url = os.getenv("CSV_API_URL", "http://csv.ccenter.uz:5000").strip()
        # compute previous month
        today = date.today()
        first_of_month = today.replace(day=1)
        prev_month_last = first_of_month - timedelta(days=1)
        report_year = prev_month_last.year
        report_month = prev_month_last.month

        # build report worksheet
        report_ws_title = "Service Level Report"
        try:
            report_ws = spreadsheet.worksheet(report_ws_title)
            report_ws.clear()
        except gspread.exceptions.WorksheetNotFound:
            report_ws = spreadsheet.add_worksheet(title=report_ws_title, rows=2000, cols=40)

        # Only create report for our single branch
        report_rows: list[list[object]] = []
        cols: list[str] = []

        # Fetch per-group unserved % using the CSV API (keyed by strName)
        group_levels = fetch_service_levels(csv_base_url, report_year, report_month)

        # If we have no data, skip populating the sheet entirely to avoid rows of 0%.
        if not group_levels:
            print("No unserved percentage data available; leaving 'Service Level Report' sheet empty.")
        else:
            # header row: hours/day
            from calendar import monthrange
            days_in_month = monthrange(report_year, report_month)[1]
            cols = ["Hour"] + [str(d) for d in range(1, days_in_month + 1)]
            report_rows.append(cols)

            # One table per group (strName) using fUnservedCallPercent
            for g_name in sorted(group_levels.keys()):
                lvl_map = group_levels[g_name]

                # Group title row
                report_rows.append([g_name])
                # Header row for this group
                report_rows.append(cols)

                for hour in range(24):
                    row = [f"{hour:02d}:00"]
                    for day in range(1, days_in_month + 1):
                        row.append(round(lvl_map.get((day, hour), 0.0), 2))
                    report_rows.append(row)

                # Blank line between groups
                report_rows.append([])

            if report_rows:
                report_ws.update(report_rows, range_name="A1")
                last_row = len(report_rows)
                last_col = len(cols)

                # Helper to convert 1-based column index to Excel-style letters
                def col_to_a1(col: int) -> str:
                    letters = ""
                    while col > 0:
                        col, rem = divmod(col - 1, 26)
                        letters = chr(65 + rem) + letters
                    return letters

                end_col_label = col_to_a1(last_col)
                cell_range = f"A1:{end_col_label}{last_row}"

                # formatting
                report_ws.format(
                    cell_range,
                    {"horizontalAlignment": "CENTER", "verticalAlignment": "MIDDLE"},
                )
                report_ws.format(
                    cell_range,
                    {"numberFormat": {"type": "NUMBER", "pattern": "0.00"}},
                )
                spreadsheet.batch_update({
                    "requests": [
                        {
                            "autoResizeDimensions": {
                                "dimensions": {
                                    "sheetId": report_ws.id,
                                    "dimension": "COLUMNS",
                                    "startIndex": 0,
                                    "endIndex": last_col,
                                }
                            }
                        }
                    ]
                })
        # end of new report section

        # Weekly schedules per branch
        schedule_ws_title = "Weekly Schedule"
        try:
            schedule_ws = spreadsheet.worksheet(schedule_ws_title)
            schedule_ws.clear()
        except gspread.exceptions.WorksheetNotFound:
            schedule_ws = spreadsheet.add_worksheet(title=schedule_ws_title, rows=3000, cols=40)

        schedule_rows: list[list[object]] = []
        days = ["Пн", "Вт", "Ср", "Чт", "Пт", "Сб", "Вс"]
        coverage_ranges: list[tuple[int, int]] = []
        
        for branch_name, schedules in weekly_schedules.items():
            if ONLY_BRANCH_ID and ONLY_BRANCH_ID not in branch_name:
                continue
            # Branch name header for schedule
            schedule_rows.append(
                [branch_name]
                + [""] * 7
                + [""]
                + ["Coverage (Offer)"]
                + [""] * 23
                + [""]
                + ["Staffing"]
                + [""] * 23
                + [""]
                + ["Extra"]
                + [""] * 23
            )
            
            # Schedule header with staffing and diff blocks appended
            schedule_row_header = (
                ["Agent"] + days + [""]
                + ["День недели"] + list(range(24))
                + [""] + ["День недели"] + list(range(24))
                + [""] + ["День недели"] + list(range(24))
            )
            schedule_rows.append(schedule_row_header)
            
            # Build combined schedule + coverage + staffing + diff rows
            coverage_table = coverage.get(branch_name, {})
            staffing_table = branch_staffing.get(branch_name, {})
            max_rows = max(len(schedules), len(days))
            coverage_start_row = len(schedule_rows) + 1
            
            for i in range(max_rows):
                # Schedule part (columns A-H)
                if i < len(schedules):
                    agent_row = schedules[i]
                    row = [agent_row["Agent"]] + [agent_row[day] for day in days]
                else:
                    row = [""] * 8
                
                # Separator (column I)
                row.append("")
                
                # Coverage part (columns J-AH)
                if i < len(days):
                    day = days[i]
                    row.append(day)
                    for hour in range(24):
                        row.append(coverage_table.get((day, hour), 0))
                else:
                    row.extend([""] * 25)
                
                # Separator between coverage and staffing
                row.append("")
                
                # Staffing block (columns after AJ)
                if i < len(days):
                    day = days[i]
                    row.append(day)
                    for hour in range(24):
                        row.append(staffing_table.get((day, hour), 0))
                else:
                    row.extend([""] * 25)
                
                # Separator between staffing and diff
                row.append("")
                
                # Diff/extra block
                if i < len(days):
                    day = days[i]
                    row.append(day)
                    for hour in range(24):
                        offer = coverage_table.get((day, hour), 0)
                        demand = staffing_table.get((day, hour), 0)
                        diff = offer - demand
                        # show negative value when demand exceeds offer
                        row.append(diff)
                else:
                    row.extend([""] * 25)
                
                schedule_rows.append(row)
            
            coverage_ranges.append((coverage_start_row, coverage_start_row + len(days) - 1))
            schedule_rows.append([""] * 34 + [""] * 25 + [""] * 25)

        if not schedule_rows:
            schedule_rows = [[""] * 34]

        schedule_ws.update(schedule_rows, range_name="A1")
        schedule_last_row = len(schedule_rows)
        
        # Format schedule columns (A-H)
        schedule_ws.format(
            f"A1:H{schedule_last_row}",
            {
                "horizontalAlignment": "CENTER",
                "verticalAlignment": "MIDDLE",
                "borders": {
                    "top": {"style": "SOLID"},
                    "bottom": {"style": "SOLID"},
                    "left": {"style": "SOLID"},
                    "right": {"style": "SOLID"},
                },
            },
        )
        
        # Format coverage columns (J-AH), staffing (AJ-AJ+24), and diff (BK and onward)
        schedule_ws.format(
            f"J1:BK{schedule_last_row}",
            {
                "horizontalAlignment": "CENTER",
                "verticalAlignment": "MIDDLE",
                "borders": {
                    "top": {"style": "SOLID"},
                    "bottom": {"style": "SOLID"},
                    "left": {"style": "SOLID"},
                    "right": {"style": "SOLID"},
                },
            },
        )
        
        # Add conditional formatting for coverage, staffing and diff data
        coverage_format_requests = []
        for start_row, end_row in coverage_ranges:
            # coverage block
            coverage_format_requests.append(
                {
                    "addConditionalFormatRule": {
                        "rule": {
                            "ranges": [
                                {
                                    "sheetId": schedule_ws.id,
                                    "startRowIndex": start_row - 1,
                                    "endRowIndex": end_row,
                                    "startColumnIndex": 10,
                                    "endColumnIndex": 34,
                                }
                            ],
                            "gradientRule": {
                                "minpoint": {
                                    "color": {"red": 1, "green": 1, "blue": 1},
                                    "type": "MIN",
                                },
                                "maxpoint": {
                                    "color": {"red": 0.39, "green": 0.75, "blue": 0.48},
                                    "type": "MAX",
                                },
                            },
                        },
                        "index": 0,
                    }
                }
            )
            # staffing block
            coverage_format_requests.append(
                {
                    "addConditionalFormatRule": {
                        "rule": {
                            "ranges": [
                                {
                                    "sheetId": schedule_ws.id,
                                    "startRowIndex": start_row - 1,
                                    "endRowIndex": end_row,
                                    "startColumnIndex": 35,
                                    "endColumnIndex": 60,
                                }
                            ],
                            "gradientRule": {
                                "minpoint": {
                                    "color": {"red": 1, "green": 1, "blue": 1},
                                    "type": "MIN",
                                },
                                "maxpoint": {
                                    "color": {"red": 0.39, "green": 0.75, "blue": 0.48},
                                    "type": "MAX",
                                },
                            },
                        },
                        "index": 0,
                    }
                }
            )
            # diff block uses same gradient
            coverage_format_requests.append(
                {
                    "addConditionalFormatRule": {
                        "rule": {
                            "ranges": [
                                {
                                    "sheetId": schedule_ws.id,
                                    "startRowIndex": start_row - 1,
                                    "endRowIndex": end_row,
                                    "startColumnIndex": 61,
                                    "endColumnIndex": 84,
                                }
                            ],
                            "gradientRule": {
                                "minpoint": {
                                    "color": {"red": 1, "green": 1, "blue": 1},
                                    "type": "MIN",
                                },
                                "maxpoint": {
                                    "color": {"red": 0.39, "green": 0.75, "blue": 0.48},
                                    "type": "MAX",
                                },
                            },
                        },
                        "index": 0,
                    }
                }
            )
        
        # Auto-resize and apply conditional formatting for full width
        coverage_format_requests.append(
            {
                "autoResizeDimensions": {
                    "dimensions": {
                        "sheetId": schedule_ws.id,
                        "dimension": "COLUMNS",
                        "startIndex": 0,
                        "endIndex": 84,
                    }
                }
            }
        )
        
        spreadsheet.batch_update({"requests": coverage_format_requests})

        print(f"Successfully wrote {len(items)} groups (with branch, service, incoming calls, and hourly inbound) to Google Sheets")
        print(f"Spreadsheet: https://docs.google.com/spreadsheets/d/{sheet_id}")
        
    except Exception as e:
        print(f"Error writing to Google Sheets: {e}")
        raise


def main() -> None:
    # Load environment variables
    load_dotenv(Path(__file__).with_name(".env"))
    
    base_url = os.getenv("AUTO_SOV_API_URL", "https://auto-sov.kontaktmarkazi.uz").strip()
    token = os.getenv("TOKEN_AUTH", "").strip()
    google_sheets_key = os.getenv("GOOGLE_SHEETS_KEY", "").strip()
    sheet_id = os.getenv("GOOGLE_SHEETS_ID", "1EAgLGuwmsbks7pFZ_7rL70e1KDs2DcrbzrC33pLQxYo").strip()
    
    if not token:
        print("Error: TOKEN_AUTH not set in .env")
        return
    
    if not google_sheets_key:
        print("Error: GOOGLE_SHEETS_KEY not set in .env")
        return
    
    if not sheet_id:
        print("Error: GOOGLE_SHEETS_ID not set in .env")
        return
    
    # Load branches configuration
    branches_path = Path(__file__).with_name("branches.json")
    branches_config = load_branches(branches_path)
    if not branches_config:
        print("Warning: branches.json not found or empty. Groups will not have branch information.")
    
    # Fetch all groups and their assigned services and branches
    items, hourly_incoming, hourly_stats, branch_staffing = fetch_groups_and_services(base_url, token, branches_config)
    
    if not items:
        print("No groups found")
        return
    
    # Write to Google Sheets
    weekly_schedules, coverage = build_weekly_schedule(branch_staffing)
    write_to_google_sheets(sheet_id, items, google_sheets_key, hourly_incoming, hourly_stats, branch_staffing, weekly_schedules, coverage)


if __name__ == "__main__":
    main()

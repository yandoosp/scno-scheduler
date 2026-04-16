import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from dataclasses import dataclass
from typing import Set, List, Dict, Optional
from pathlib import Path

# Canonical time slots used in the schedule (and the only ones accepted from Excel).
VALID_TIMES = [
    '8 AM - 9 AM', '9 AM - 10 AM', '10 AM - 11 AM', '11 AM - 12 PM',
    '12 PM - 1 PM', '1 PM - 2 PM', '2 PM - 3 PM', '3 PM - 4 PM', '4 PM - 5 PM'
]
VALID_DATES = [
    'February 2nd (Monday)', 'February 3rd (Tuesday)',
    'February 4th (Wednesday)', 'February 5th (Thursday)'
]


@dataclass(frozen=True)
class TimeSlot:
    date: str
    time: str
    
    def __hash__(self):
        return hash((self.date, self.time))
    
    def __eq__(self, other):
        return self.date == other.date and self.time == other.time


@dataclass
class Candidate:
    id: int
    name: str
    email: str
    available_slots: Set[TimeSlot]
    
    def __hash__(self):
        return hash(self.id)


@dataclass
class Interviewer:
    id: int
    name: str
    email: str
    available_slots: Set[TimeSlot]
    
    def __hash__(self):
        return hash(self.id)


@dataclass
class Assignment:
    candidate: Candidate
    time_slot: TimeSlot
    room: int


class ScheduleState:
    def __init__(self):
        self.assignments: List[Assignment] = []
        self.room_usage: Dict[TimeSlot, Set[int]] = {}
    
    def copy(self):
        new_state = ScheduleState()
        new_state.assignments = self.assignments.copy()
        new_state.room_usage = {k: v.copy() for k, v in self.room_usage.items()}
        return new_state
    
    def add_assignment(self, assignment: Assignment):
        self.assignments.append(assignment)
        
        if assignment.time_slot not in self.room_usage:
            self.room_usage[assignment.time_slot] = set()
        self.room_usage[assignment.time_slot].add(assignment.room)


def _normalize_time_string(s: str) -> str:
    """Normalize time slot strings so en-dash/em-dash match hyphen (e.g. '3 PM – 4 PM' -> '3 PM - 4 PM')."""
    return s.replace('\u2013', '-').replace('\u2014', '-')  # en-dash, em-dash -> hyphen

def parse_time_slots(slot_string: str, only_valid: bool = False) -> Set[str]:
    """Parse semicolon-separated time strings. If only_valid=True, keep only strings in VALID_TIMES."""
    if pd.isna(slot_string):
        return set()
    slots = [_normalize_time_string(s.strip()) for s in str(slot_string).split(';') if s.strip()]
    out = set(slots)
    if only_valid:
        out = {t for t in out if t in VALID_TIMES}
    return out


def parse_candidates(filepath: str) -> List[Candidate]:
    df = pd.read_excel(filepath)
    candidates = []
    
    for idx, row in df.iterrows():
        available_slots = set()
        
        for date_col in VALID_DATES:
            if date_col in df.columns:
                time_slots = parse_time_slots(row[date_col], only_valid=True)
                for time in time_slots:
                    available_slots.add(TimeSlot(date_col, time))
        
        if available_slots:
            name = str(row.get('Full Name', row.get('Name', f'Candidate_{idx}')))
            email = str(row.get('MSU Email Address', row.get('Email', '')))
            
            candidates.append(Candidate(
                id=idx,
                name=name,
                email=email,
                available_slots=available_slots
            ))
    
    return candidates


def parse_interviewers(filepath: str) -> List[Interviewer]:
    df = pd.read_excel(filepath)
    interviewers = []
    
    for idx, row in df.iterrows():
        if 'Are you available to be an interviewer during interview week?' in df.columns:
            available = str(row['Are you available to be an interviewer during interview week?']).lower()
            if available != 'yes':
                continue
        
        available_slots = set()
        
        for date_col in VALID_DATES:
            if date_col in df.columns:
                time_slots = parse_time_slots(row[date_col], only_valid=True)
                for time in time_slots:
                    available_slots.add(TimeSlot(date_col, time))
        
        if available_slots:
            name = str(row.get('Full Name', row.get('Name', f'Interviewer_{idx}')))
            email = str(row.get('MSU Email Address', row.get('Email', '')))
            
            interviewers.append(Interviewer(
                id=idx,
                name=name,
                email=email,
                available_slots=available_slots
            ))
    
    return interviewers


def is_room_available(state: ScheduleState, time_slot: TimeSlot, room: int) -> bool:
    if time_slot in state.room_usage:
        if room in state.room_usage[time_slot]:
            return False
    return True


def get_available_interviewers(interviewers: List[Interviewer], time_slot: TimeSlot) -> List[Interviewer]:
    """Return all interviewers available for a given time slot."""
    return [i for i in interviewers if time_slot in i.available_slots]


def backtrack(candidates: List[Candidate], state: ScheduleState, 
              candidate_index: int) -> Optional[ScheduleState]:
    if candidate_index >= len(candidates):
        return state
    
    candidate = candidates[candidate_index]
    
    for time_slot in candidate.available_slots:
        for room in [1, 2, 3]:
            if is_room_available(state, time_slot, room):
                new_state = state.copy()
                assignment = Assignment(candidate, time_slot, room)
                new_state.add_assignment(assignment)
                
                result = backtrack(candidates, new_state, candidate_index + 1)
                
                if result is not None:
                    return result
    
    return None


def create_schedule_excel(assignments: List[Assignment], output_path: str, 
                          candidates: List[Candidate], interviewers: List[Interviewer]):
    wb = Workbook()
    
    # Schedule Grid Sheet
    schedule_sheet = wb.active
    schedule_sheet.title = "Schedule Grid"
    
    dates = VALID_DATES
    times = VALID_TIMES
    
    schedule_sheet['A1'] = 'Time Slot'
    schedule_sheet['B1'] = 'Room 1'
    schedule_sheet['C1'] = 'Room 2'
    schedule_sheet['D1'] = 'Room 3'
    schedule_sheet['E1'] = 'Available Interviewers'
    
    header_font = Font(bold=True, color='FFFFFF')
    header_fill = PatternFill(start_color='366092', end_color='366092', fill_type='solid')
    
    for col in ['A', 'B', 'C', 'D', 'E']:
        schedule_sheet[f'{col}1'].font = header_font
        schedule_sheet[f'{col}1'].fill = header_fill
        schedule_sheet[f'{col}1'].alignment = Alignment(horizontal='center', vertical='center')
    
    schedule_sheet.column_dimensions['A'].width = 30
    schedule_sheet.column_dimensions['B'].width = 25
    schedule_sheet.column_dimensions['C'].width = 25
    schedule_sheet.column_dimensions['D'].width = 25
    schedule_sheet.column_dimensions['E'].width = 50
    
    row = 2
    for date in dates:
        date_row = row
        schedule_sheet[f'A{row}'] = date
        schedule_sheet[f'A{row}'].font = Font(bold=True)
        schedule_sheet[f'A{row}'].fill = PatternFill(start_color='D9E1F2', end_color='D9E1F2', fill_type='solid')
        row += 1
        
        for time in times:
            schedule_sheet[f'A{row}'] = time
            
            time_slot = TimeSlot(date, time)
            
            # Fill in candidates for each room
            for room in [1, 2, 3]:
                assignment = next((a for a in assignments 
                                 if a.time_slot == time_slot and a.room == room), None)
                
                col_letter = chr(66 + room - 1)  # B, C, D
                if assignment:
                    schedule_sheet[f'{col_letter}{row}'] = assignment.candidate.name
                    schedule_sheet[f'{col_letter}{row}'].alignment = Alignment(vertical='top')
            
            # Get all available interviewers for this time slot
            available = get_available_interviewers(interviewers, time_slot)
            if available:
                interviewer_names = ', '.join([i.name for i in available])
                schedule_sheet[f'E{row}'] = interviewer_names
                schedule_sheet[f'E{row}'].alignment = Alignment(wrap_text=True, vertical='top')
            
            row += 1
    
    # Detailed Assignments Sheet
    detail_sheet = wb.create_sheet("Detailed Assignments")
    
    detail_sheet['A1'] = 'Date'
    detail_sheet['B1'] = 'Time'
    detail_sheet['C1'] = 'Room'
    detail_sheet['D1'] = 'Candidate Name'
    detail_sheet['E1'] = 'Candidate Email'
    detail_sheet['F1'] = 'Available Interviewers'
    detail_sheet['G1'] = 'Invite Sent'
    
    for col in ['A', 'B', 'C', 'D', 'E', 'F', 'G']:
        detail_sheet[f'{col}1'].font = header_font
        detail_sheet[f'{col}1'].fill = header_fill
        detail_sheet[f'{col}1'].alignment = Alignment(horizontal='center', vertical='center')
    
    detail_sheet.column_dimensions['A'].width = 25
    detail_sheet.column_dimensions['B'].width = 20
    detail_sheet.column_dimensions['C'].width = 10
    detail_sheet.column_dimensions['D'].width = 25
    detail_sheet.column_dimensions['E'].width = 30
    detail_sheet.column_dimensions['F'].width = 60
    detail_sheet.column_dimensions['G'].width = 12
    
    def _sort_key(a: Assignment):
        di = dates.index(a.time_slot.date) if a.time_slot.date in dates else 999
        ti = times.index(a.time_slot.time) if a.time_slot.time in times else 999
        return (di, ti, a.room)

    sorted_assignments = sorted(assignments, key=_sort_key)
    
    for idx, assignment in enumerate(sorted_assignments, start=2):
        detail_sheet[f'A{idx}'] = assignment.time_slot.date
        detail_sheet[f'B{idx}'] = assignment.time_slot.time
        detail_sheet[f'C{idx}'] = assignment.room
        detail_sheet[f'D{idx}'] = assignment.candidate.name
        detail_sheet[f'E{idx}'] = assignment.candidate.email
        # Get available interviewers for this time slot
        available = get_available_interviewers(interviewers, assignment.time_slot)
        detail_sheet[f'F{idx}'] = ', '.join([i.name for i in available])
        detail_sheet[f'G{idx}'] = False  # boolean: invite not yet sent
    
    # Summary Sheet
    summary_sheet = wb.create_sheet("Summary Statistics")
    
    summary_sheet['A1'] = 'Interview Matching Summary'
    summary_sheet['A1'].font = Font(bold=True, size=14)
    
    summary_sheet['A3'] = 'Total Candidates:'
    summary_sheet['B3'] = len(candidates)
    summary_sheet['A4'] = 'Candidates Scheduled:'
    summary_sheet['B4'] = len(set(a.candidate for a in assignments))
    summary_sheet['A5'] = 'Candidates Unscheduled:'
    summary_sheet['B5'] = len(candidates) - len(set(a.candidate for a in assignments))
    
    summary_sheet['A7'] = 'Total Interviewers Available:'
    summary_sheet['B7'] = len(interviewers)
    
    summary_sheet['A9'] = 'Total Interview Slots:'
    summary_sheet['B9'] = len(assignments)
    
    # Interviewer availability per time slot
    summary_sheet['A11'] = 'Interviewer Availability by Time Slot:'
    summary_sheet['A11'].font = Font(bold=True)
    summary_sheet['A12'] = 'Date'
    summary_sheet['B12'] = 'Time'
    summary_sheet['C12'] = 'Available Interviewers Count'
    summary_sheet['A12'].font = Font(bold=True)
    summary_sheet['B12'].font = Font(bold=True)
    summary_sheet['C12'].font = Font(bold=True)
    
    row = 13
    for date in dates:
        for time in times:
            time_slot = TimeSlot(date, time)
            available = get_available_interviewers(interviewers, time_slot)
            if available:
                summary_sheet[f'A{row}'] = date
                summary_sheet[f'B{row}'] = time
                summary_sheet[f'C{row}'] = len(available)
                row += 1
    
    total_possible_slots = len(dates) * len(times) * 3
    summary_sheet[f'A{row + 1}'] = 'Total Room Capacity:'
    summary_sheet[f'B{row + 1}'] = total_possible_slots
    summary_sheet[f'A{row + 2}'] = 'Rooms Used:'
    summary_sheet[f'B{row + 2}'] = len(assignments)
    summary_sheet[f'A{row + 3}'] = 'Room Utilization Rate:'
    summary_sheet[f'B{row + 3}'] = f"{len(assignments) / total_possible_slots * 100:.1f}%"
    
    summary_sheet.column_dimensions['A'].width = 30
    summary_sheet.column_dimensions['B'].width = 25
    summary_sheet.column_dimensions['C'].width = 30
    
    wb.save(output_path)


def run_scheduler(candidate_file: Path, interviewer_file: Path, output_file: Path):
    print("Parsing candidate availability...")
    candidates = parse_candidates(candidate_file.as_posix())
    
    print("Parsing interviewer availability...")
    interviewers = parse_interviewers(interviewer_file.as_posix())
    
    if not candidates:
        print("ERROR: No valid candidates found in the input file")
        return
    
    if not interviewers:
        print("ERROR: No valid interviewers found in the input file")
        return
    
    candidates_sorted = sorted(candidates, key=lambda c: len(c.available_slots))
    
    print(f"\nRunning room assignment algorithm...")
    print(f"Candidates to schedule: {len(candidates_sorted)}")
    print(f"Available interviewers: {len(interviewers)}")
    
    initial_state = ScheduleState()
    result = backtrack(candidates_sorted, initial_state, 0)
    
    if result is None:
        print("\nERROR: No complete solution found. Unable to schedule all candidates.")
        print("This may be due to insufficient room availability or conflicting schedules.")
        return
    
    print(f"\n{'='*60}")
    print("SCHEDULING SUMMARY")
    print(f"{'='*60}")
    print(f"Total Candidates: {len(candidates)}")
    print(f"Candidates Successfully Scheduled: {len(result.assignments)}")
    print(f"Candidates Unscheduled: {len(candidates) - len(result.assignments)}")
    print(f"\nTotal Interviewers Available: {len(interviewers)}")
    
    print(f"\nTotal Interview Slots Created: {len(result.assignments)}")
    
    total_capacity = 4 * 9 * 3
    utilization = (len(result.assignments) / total_capacity) * 100
    print(f"\nRoom Utilization: {len(result.assignments)}/{total_capacity} slots ({utilization:.1f}%)")
    print(f"{'='*60}\n")
    
    print("Creating Excel output...")
    create_schedule_excel(result.assignments, output_file.as_posix(), candidates, interviewers)
    print(f"Schedule saved to: {output_file.as_posix()}")


if __name__ == "__main__":
    run_scheduler(
        Path('datasets/candidate_availability.xlsx'),
        Path('datasets/interviewer_availability.xlsx'),
        Path('schedule.xlsx')
    )
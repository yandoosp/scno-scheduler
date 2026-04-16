from interviewer_scheduler import run_scheduler
from calendar_automation import run_pipeline
from pathlib import Path

run_scheduler(
    Path('datasets/candidate_availability.xlsx'),
    Path('datasets/interviewer_availability.xlsx'),
    Path('schedule.xlsx')
)

run_pipeline(Path('schedule.xlsx'))
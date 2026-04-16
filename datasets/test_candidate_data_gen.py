import pandas as pd
import random
from datetime import datetime

# Candidate names for test data
first_names = [
    'Emma', 'Liam', 'Olivia', 'Noah', 'Ava', 'Ethan', 'Sophia', 'Mason',
    'Isabella', 'William', 'Mia', 'James', 'Charlotte', 'Benjamin', 'Amelia',
    'Lucas', 'Harper', 'Henry', 'Evelyn', 'Alexander', 'Abigail', 'Michael',
    'Emily', 'Daniel', 'Elizabeth', 'Matthew', 'Sofia', 'Jackson', 'Avery',
    'Sebastian', 'Ella', 'David', 'Scarlett', 'Joseph', 'Grace', 'Carter',
    'Chloe', 'Owen', 'Victoria', 'Wyatt', 'Riley', 'John', 'Aria', 'Jack',
    'Lily', 'Luke', 'Aubrey', 'Jayden', 'Zoey', 'Dylan'
]

last_names = [
    'Smith', 'Johnson', 'Williams', 'Brown', 'Jones', 'Garcia', 'Miller',
    'Davis', 'Rodriguez', 'Martinez', 'Hernandez', 'Lopez', 'Gonzalez',
    'Wilson', 'Anderson', 'Thomas', 'Taylor', 'Moore', 'Jackson', 'Martin',
    'Lee', 'Perez', 'Thompson', 'White', 'Harris', 'Sanchez', 'Clark',
    'Ramirez', 'Lewis', 'Robinson', 'Walker', 'Young', 'Allen', 'King',
    'Wright', 'Scott', 'Torres', 'Nguyen', 'Hill', 'Flores', 'Green',
    'Adams', 'Nelson', 'Baker', 'Hall', 'Rivera', 'Campbell', 'Mitchell',
    'Carter', 'Roberts'
]

# Available time slots
time_slots = [
    '8 AM - 9 AM',
    '9 AM - 10 AM',
    '10 AM - 11 AM',
    '11 AM - 12 PM',
    '12 PM - 1 PM',
    '1 PM - 2 PM',
    '2 PM - 3 PM',
    '3 PM - 4 PM',
    '4 PM - 5 PM'
]

dates = [
    'February 2nd (Monday)',
    'February 3rd (Tuesday)',
    'February 4th (Wednesday)',
    'February 5th (Thursday)'
]

def generate_availability_pattern():
    """Generate realistic availability patterns for candidates"""
    pattern_type = random.choice(['flexible', 'morning', 'afternoon', 'limited', 'very_limited'])
    
    availability = {date: [] for date in dates}
    
    if pattern_type == 'flexible':
        # Available most times (6-8 slots per day)
        for date in dates:
            num_slots = random.randint(6, 8)
            availability[date] = random.sample(time_slots, num_slots)
    
    elif pattern_type == 'morning':
        # Prefers morning slots (8 AM - 1 PM)
        morning_slots = time_slots[:5]
        for date in dates:
            num_slots = random.randint(3, 5)
            availability[date] = random.sample(morning_slots, num_slots)
    
    elif pattern_type == 'afternoon':
        # Prefers afternoon slots (12 PM - 5 PM)
        afternoon_slots = time_slots[4:]
        for date in dates:
            num_slots = random.randint(3, 5)
            availability[date] = random.sample(afternoon_slots, num_slots)
    
    elif pattern_type == 'limited':
        # Available 3-5 slots per day
        for date in dates:
            num_slots = random.randint(3, 5)
            availability[date] = random.sample(time_slots, num_slots)
    
    else:  # very_limited
        # Only available 1-3 slots per day (challenging case)
        for date in dates:
            num_slots = random.randint(1, 3)
            availability[date] = random.sample(time_slots, num_slots)
    
    # Randomly make some days completely unavailable (20% chance per day)
    for date in dates:
        if random.random() < 0.2:
            availability[date] = []
    
    return availability

def generate_candidates(num_candidates=30):
    """Generate test candidate data"""
    
    candidates = []
    used_names = set()
    
    for i in range(num_candidates):
        # Generate unique name
        while True:
            first = random.choice(first_names)
            last = random.choice(last_names)
            full_name = f"{first} {last}"
            if full_name not in used_names:
                used_names.add(full_name)
                break
        
        # Generate email
        email = f"{first.lower()}{last.lower()}@msu.edu"
        
        # Generate random submission time
        start_time = f"1/{random.randint(15, 30)}/2026 {random.randint(8, 20)}:{random.randint(10, 59)}"
        end_time = f"1/{random.randint(15, 30)}/2026 {random.randint(8, 20)}:{random.randint(10, 59)}"
        
        # Generate availability
        availability = generate_availability_pattern()
        
        candidate = {
            'Id': i + 1,
            'Start time': start_time,
            'Completion time': end_time,
            'Email': email,
            'Name': first,
            'Full Name': full_name,
            'MSU Email Address': email,
            'February 2nd (Monday)': ';'.join(availability['February 2nd (Monday)']) + ';' if availability['February 2nd (Monday)'] else '',
            'February 3rd (Tuesday)': ';'.join(availability['February 3rd (Tuesday)']) + ';' if availability['February 3rd (Tuesday)'] else '',
            'February 4th (Wednesday)': ';'.join(availability['February 4th (Wednesday)']) + ';' if availability['February 4th (Wednesday)'] else '',
            'February 5th (Thursday)': ';'.join(availability['February 5th (Thursday)']) + ';' if availability['February 5th (Thursday)'] else ''
        }
        
        candidates.append(candidate)
    
    return pd.DataFrame(candidates)

# Generate different sizes of test data
print("Generating test candidate data...")

# Large dataset (50 candidates)
df_large = generate_candidates(50)
df_large.to_excel('datasets/test_candidates_availability.xlsx', index=False)
print(f"✓ Generated datasets/test_candidates_availability.xlsx (50 candidates)")


print("\n" + "="*60)
print("Test data generation complete!")
print("="*60)
print("\nGenerated files:")
print("  - datasets/test_candidates_availability.xlsx (50 candidates)")
print("\nAvailability patterns include:")
print("  - Flexible: Available most time slots (6-8 per day)")
print("  - Morning preference: 8 AM - 1 PM")
print("  - Afternoon preference: 12 PM - 5 PM")
print("  - Limited: 3-5 slots per day")
print("  - Very limited: 1-3 slots per day")
print("  - Some candidates have days with no availability")
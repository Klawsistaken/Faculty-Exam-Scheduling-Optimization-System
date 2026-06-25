from flask import Flask, render_template_string, send_file
import pandas as pd
import random
from collections import defaultdict
import pdfkit
import io

# ----------------------------
# Starting Flask application
# ------------------------------
app = Flask(__name__)

# ------------------------------
# General info: Days, Hours, and Weeks.
# -----------------------------
DAYS = ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday']
HOURS = ['09:30', '11:30', '13:30', '15:30', '17:30']
WEEKS = ['Week 1', 'Week 2']

# ------------------------------
# Rooms and their capacities. (//3 for exam capacity.)
# -----------------------------
ROOMS = {
    'EZ0-D01': 143//3, 'EZ0-D02': 143//3, 'EZ0-D03': 70//3, 'EZ0-D04': 67//3,
    'EZ0-D05': 40//3, 'EZ0-D06': 118//3, 'EZ1-D01': 118//3, 'EZ2-D01': 63//3,
    'EZ2-D02': 63//3, 'EZ2-D03': 40//3, 'EZ3-D01': 70//3, 'EZ3-D02': 140//3, 'EZ4-D01': 135//3,
    'VT1-D01': 143//3, 'VT1-D02': 106//3, 'VT1-D03': 38//3, 'VT1-D04': 93//3, 'VT1-D05': 146//3,
    'VT2-D01': 140//3, 'VT2-D02': 106//3, 'VT2-D03': 39//3, 'VT2-D04': 93//3, 'VT2-D05': 144//3,
    'VT3-D01': 138//3, 'VT3-D02': 39//3, 'VT3-D03': 139//3, 'VT4-D01': 138//3, 'VT4-D02': 39//3, 'VT4-D03': 144//3,
    'VT5-D01': 93//3, 'IN102': 81//3, 'IN105': 81//3, 'IN106': 81//3
}

# ----------------------------
# Common courses:
# ------------------------------
COMMON_COURSES = {
    'MTH101': {'time': ('Monday', '09:30'), 'rooms': ['VT1-D01','VT1-D02','VT1-D04','VT1-D05','VT2-D01','VT2-D04','VT4-D01']},
    'MAT101': {'time': ('Monday', '09:30'), 'rooms': ['VT2-D05','VT3-D01','VT3-D03']},
    'MAT102': {'time': ('Monday', '09:30'), 'rooms': ['VT2-D02']},
    'MTH102': {'time': ('Monday', '13:30'), 'rooms': ['VT1-D01','VT1-D02','VT1-D05']},
    'PHY102': {'time': ('Tuesday', '09:30'), 'rooms': ['VT1-D01','VT1-D02','VT1-D04','VT1-D05','VT2-D01','VT2-D02']},
    'FIZ102': {'time': ('Tuesday', '09:30'), 'rooms': ['VT4-D01']},
    'FIZ101': {'time': ('Tuesday', '11:30'), 'rooms': ['EZ0-D01','EZ0-D02','EZ0-D03','EZ0-D04','EZ0-D05','EZ0-D06']},
    'PHY101': {'time': ('Tuesday', '13:30'), 'rooms': ['VT1-D01','VT1-D02','VT1-D04','VT1-D05','VT2-D01','VT2-D02','VT2-D04','VT2-D05','VT3-D01','VT3-D03','VT4-D01']},
    'CHM101': {'time': ('Wednesday', '09:30'), 'rooms': ['VT1-D01','VT1-D02','VT1-D04','VT1-D05','VT2-D01','VT2-D02','VT3-D01','VT3-D03','VT4-D01','VT4-D03']},
    'CHM104': {'time': ('Wednesday', '09:30'), 'rooms': ['VT2-D04','VT2-D05']},
    'KIM101': {'time': ('Wednesday', '13:30'), 'rooms': ['VT1-D01','VT1-D02','VT1-D04','VT1-D05','VT2-D01','VT2-D02','VT2-D04','VT2-D05']},
    'MTH251': {'time': ('Thursday', '09:30'), 'rooms': ['VT2-D05','VT3-D01','VT3-D03']},
    'MAT251': {'time': ('Thursday', '09:30'), 'rooms': ['VT2-D02','VT2-D04']},
    'MTH113': {'time': ('Thursday', '13:30'), 'rooms': ['VT1-D01','VT1-D04','VT1-D05']}
}

# ----------------------------
# Read Excel file and extract number of students. Still doesn't understand how this works.
# ------------------------------
excel_file = r"finallistesi.xlsx"
courses_df = pd.read_excel(excel_file, engine='openpyxl')
courses_df['NUMBER OF STUDENTS'] = courses_df['NUMBER OF STUDENTS'].apply(lambda x: int(eval(str(x))))

# ------------------------------
# All courses and courses to exclude from random assignment.
# ----------------------------
all_courses = courses_df.set_index('COURSE CODE')['NUMBER OF STUDENTS'].to_dict()
EXCLUDE_COURSES = ['ELE210+OTO310','ECC317','EET104+MOD317']
random_courses = {c: s for c, s in all_courses.items() if c not in COMMON_COURSES and c not in EXCLUDE_COURSES}

# ----------------------------
# Function to assign a course to rooms based on capacity:
# ------------------------------
def assign_course_to_room(course, num_students, available_rooms):
    rooms_sorted = sorted(available_rooms.items(), key=lambda x: x[1], reverse=True)
    assigned = []
    remaining = num_students
    for room, cap in rooms_sorted:
        if remaining <= 0:
            break
        if cap >= 1:
            assigned.append(room)
            remaining -= cap
    return assigned

# ------------------------------
# Function to determine color by room code by AI. Not mine.
# ------------------------------
def get_color_by_room(room):
    if room.startswith('VT'):
        return '#cce5ff'
    elif room.startswith('EZ'):
        return '#d4edda'
    else:
        return '#fff3cd'

# ------------------------------
# Function to generate a schedule. "The Brain".
# ------------------------------
def generate_schedule():
    schedule = defaultdict(lambda: defaultdict(list))
    room_occupancy = {week: {f"{day} {hour}": set() for day in DAYS for hour in HOURS} for week in WEEKS}

    #Common courses
    for course, info in COMMON_COURSES.items():
        day, hour = info['time']
        assigned_rooms = []
        for room in info['rooms']:
            if room not in room_occupancy['Week 1'][f"{day} {hour}"]:
                assigned_rooms.append(room)
                room_occupancy['Week 1'][f"{day} {hour}"].add(room)
        schedule['Week 1'][f"{day} {hour}"].append((course, assigned_rooms))

    #Random courses
    courses_list = list(random_courses.items())
    random.shuffle(courses_list)

    for week in WEEKS:
        day_index = 0
        hour_index = 0
        for course, students in courses_list:
            placed = False
            attempts = 0
            while not placed and attempts < len(DAYS)*len(HOURS):
                day = DAYS[day_index % len(DAYS)]
                hour = HOURS[hour_index % len(HOURS)]
                slot = f"{day} {hour}"
                available_rooms = {r: cap for r, cap in ROOMS.items() if r not in room_occupancy[week][slot]}
                assigned_rooms = assign_course_to_room(course, students, available_rooms)
                if assigned_rooms:
                    schedule[week][slot].append((course, assigned_rooms))
                    for r in assigned_rooms:
                        room_occupancy[week][slot].add(r)
                    placed = True
                hour_index += 1
                if hour_index >= len(HOURS):
                    hour_index = 0
                    day_index += 1
                attempts += 1
            if not placed:
                print(f"No available slot for {course} ")  # warning to console
    return schedule


# -----------------------------
# Flask route for homepage
# -----------------------------
@app.route("/")
def index():
    schedule = generate_schedule()
    saturday_specials = {
        'Saturday 09:30': 'ELE210+OTO310 "First Group"',
        'Saturday 11:30': 'ELE210+OTO310 "Second Group"',
        'Saturday 13:30': 'ECC317',
        'Saturday 15:30': 'EET104+MOD317'
    }

    html = """<!DOCTYPE html><html><head><title>Final Exam Schedule</title>
    <style>
    table {border-collapse: collapse; width: 95%; margin-bottom: 30px;}
    th, td {border: 1px solid #999; padding: 10px; text-align: left; border-radius: 4px;}
    .hour-gap {height: 12px;}
    .day-gap {height: 25px;}
    </style>
    </head><body>
    <h1>Final Exam Schedule</h1>

    <!-- Generate New Program & Download PDF buttons -->
    <form method="get" style="margin-bottom: 20px; display:inline-block;">
        <button type="submit">Generate New Program</button>
    </form>
    <form method="get" action="/download_pdf" style="margin-bottom: 20px; display:inline-block; margin-left:10px;">
        <button type="submit">Download PDF</button>
    </form>

    <h2>Saturday Special Courses (Innovation Central Computer Lab.201)</h2>
    <table><tr><th>Time</th><th>Course</th><th>Room</th></tr>
    {% for slot, course in saturday_specials.items() %}
    {% set color = '#cce5ff' if 'VT' in course else '#d4edda' %}
    <tr style="background-color: {{ color }};">
        <td>{{ slot }}</td><td>{{ course }}</td><td>Innovation Central Computer Lab.201</td>
    </tr>
    {% endfor %}
    </table>

    {% for week, days in schedule.items() %}
        <h2>{{ week }}</h2>
        <table>
        <tr><th>Time</th><th>Course</th><th>Room(s)</th></tr>
        {% set prev_day = "" %}
        {% for slot, courses in days.items() %}
            {% set day = slot.split()[0] %}
            {% if prev_day != "" and prev_day != day %}
                <tr class="day-gap"><td colspan="3"></td></tr>
            {% endif %}
            <tr>
                <td>{{ slot }}</td>
                <td>{% for course, rooms in courses %}{{ course }}<br>{% endfor %}</td>
                <td>{% for course, rooms in courses %}{{ rooms|join(', ') }}<br>{% endfor %}</td>
            </tr>
            <tr class="hour-gap"><td colspan="3"></td></tr>
            {% set prev_day = day %}
        {% endfor %}
        </table>
    {% endfor %}
    </body></html>
    """

    return render_template_string(html, schedule=schedule, saturday_specials=saturday_specials)

# -----------------------------
# Flask route for PDF download
# -----------------------------
@app.route("/download_pdf")
def download_pdf():
    schedule = generate_schedule()
    saturday_specials = {
        'Saturday 09:30': 'ELE210+OTO310 "First Group"',
        'Saturday 11:30': 'ELE210+OTO310 "Second Group"',
        'Saturday 13:30': 'ECC317',
        'Saturday 15:30': 'EET104+MOD317'
    }
    html_content = render_template_string(
        """<!DOCTYPE html><html><head><title>Final Exam Schedule</title>
        <style>
        table {border-collapse: collapse; width: 95%; margin-bottom: 30px;}
        th, td {border: 1px solid #999; padding: 10px; text-align: left; border-radius: 4px;}
        .hour-gap {height: 12px;}
        .day-gap {height: 25px;}
        </style>
        </head><body>
        <h1>Final Exam Schedule</h1>

        <h2>Saturday Special Courses (Innovation Central Computer Lab.201)</h2>
        <table><tr><th>Time</th><th>Course</th><th>Room</th></tr>
        {% for slot, course in saturday_specials.items() %}
        {% set color = '#cce5ff' if 'VT' in course else '#d4edda' %}
        <tr style="background-color: {{ color }};">
            <td>{{ slot }}</td><td>{{ course }}</td><td>Innovation Central Computer Lab.201</td>
        </tr>
        {% endfor %}
        </table>

        {% for week, days in schedule.items() %}
            <h2>{{ week }}</h2>
            <table>
            <tr><th>Time</th><th>Course</th><th>Room(s)</th></tr>
            {% set prev_day = "" %}
            {% for slot, courses in days.items() %}
                {% set day = slot.split()[0] %}
                {% if prev_day != "" and prev_day != day %}
                    <tr class="day-gap"><td colspan="3"></td></tr>
                {% endif %}
                <tr>
                    <td>{{ slot }}</td>
                    <td>{% for course, rooms in courses %}{{ course }}<br>{% endfor %}</td>
                    <td>{% for course, rooms in courses %}{{ rooms|join(', ') }}<br>{% endfor %}</td>
                </tr>
                <tr class="hour-gap"><td colspan="3"></td></tr>
                {% set prev_day = day %}
            {% endfor %}
            </table>
        {% endfor %}
        </body></html>
        """,
        schedule=schedule, saturday_specials=saturday_specials
    )
    pdf = pdfkit.from_string(html_content, False)
    return send_file(io.BytesIO(pdf), mimetype='application/pdf', download_name='exam_schedule.pdf')

# ------------------------------
# Run the application
# ------------------------------
if __name__ == "__main__":
    app.run(debug=True)

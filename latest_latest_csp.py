import pandas as pd
import tkinter as tk
from tkinter import Tk, simpledialog, messagebox
from openpyxl import load_workbook, Workbook
from tkinter.filedialog import askopenfilename
import random
import re 

class DataPreparer:
    def __init__(self, file_path):
        """
        Initialize the DataPreparer with the given file path to an Excel file.

        Args:
            file_path (str): Path to the Excel file.
        """
        self.file_path = file_path
        self.sheet_names = []
        self.all_sheets = {}
        self.courses = {}
        self.instructors = []
        self.lab_types = set() # --- NEW: To store all unique lab types ---
        self._load_data()

    def _load_data(self):
        """
        Load data from the Excel file and process it to extract course and instructor information.
        """
        # Load sheet names
        try:
            self.sheet_names = pd.ExcelFile(self.file_path).sheet_names
        except Exception as e:
            messagebox.showerror("Error", f"Failed to read Excel file: {e}")
            raise

        # Load all sheets
        for sheet_name in self.sheet_names:
            try:
                self.all_sheets[sheet_name] = pd.read_excel(self.file_path, sheet_name=sheet_name)
            except Exception as e:
                print(f"Warning: Could not read sheet '{sheet_name}'. Skipping. Error: {e}")

        # Remove 'Professors' sheet and sort remaining sheet names
        if 'Professors' in self.sheet_names:
            self.sheet_names.remove('Professors')
        
        if not self.sheet_names:
            messagebox.showerror("Error", "No valid semester sheets found (e.g., 'Sem1', 'Sem3'). Make sure 'Professors' sheet is named correctly if it exists.")
            raise ValueError("No valid semester sheets found.")
            
        self.sheet_names.sort()

        for sheet_name in self.sheet_names:
            # --- NEW: Check for required columns ---
            required_cols = ['Branch', 'Course', 'Course Instructor', 'Course Type']
            if not all(col in self.all_sheets[sheet_name].columns for col in required_cols):
                print(f"Warning: Sheet '{sheet_name}' is missing one of {required_cols}. Skipping sheet.")
                continue

            # --- NEW: Make 'Lab Type' column optional ---
            if 'Lab Type' not in self.all_sheets[sheet_name].columns:
                self.all_sheets[sheet_name]['Lab Type'] = pd.NA
            
            # --- FIX: Make 'Combined With' column optional ---
            if 'Combined With' not in self.all_sheets[sheet_name].columns:
                self.all_sheets[sheet_name]['Combined With'] = pd.NA

            for index, row in self.all_sheets[sheet_name].iterrows():
                branch = str(row['Branch']).strip().lower()
                course = str(row['Course']).strip()
                course_type_raw = str(row['Course Type']).strip() # e.g., "2L+2H"
                instructor = str(row['Course Instructor']).strip()
                combined_with = str(row['Combined With']).strip()
                lab_type = str(row['Lab Type']).strip() # e.g., "CS Lab"

                # Parse Course Type
                lectures = 0
                lab_hours = 0
                
                # Regex to find lectures (e.g., "2L") and labs (e.g., "2H")
                lec_match = re.search(r'(\d+)L', course_type_raw.upper())
                lab_match = re.search(r'(\d+)H', course_type_raw.upper())
                
                if lec_match:
                    lectures = int(lec_match.group(1))
                if lab_match:
                    lab_hours = int(lab_match.group(1))
                
                # If no L or H found, skip this course as it has no hours
                if lectures == 0 and lab_hours == 0:
                    print(f"Warning: Course '{course}' has invalid type '{course_type_raw}'. Skipping.")
                    continue
                
                # Add instructor to the instructor list if not already present
                if instructor and instructor not in self.instructors:
                    self.instructors.append(instructor)
                
                # --- NEW: Add lab type to the set ---
                if pd.notna(lab_type) and lab_type != 'nan' and lab_type:
                    self.lab_types.add(lab_type)

                # Create a key for the semester and branch
                key = f"{sheet_name.lower()}_{branch}"

                # Initialize the list for the key if not already present
                if key not in self.courses:
                    self.courses[key] = []

                # Append course information to the semester key
                # --- REVISED: Store parsed hours and lab type ---
                self.courses[key].append([course, lectures, lab_hours, instructor, combined_with, lab_type])

    def get_courses(self):
        return self.courses

    def get_instructors(self):
        return self.instructors
        
    def get_lab_types(self): # --- NEW ---
        return list(self.lab_types)


class TimeTableSolver:
    def __init__(self, instructors, courses, lab_types):
        """
        Initialize the solver with instructors, courses, and lab types.
        """
        self.instructors = instructors
        self.courses = courses
        self.lab_types = lab_types # --- NEW ---

        # Base timetable structure
        self.all_days = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday"]
        self.all_times = ["9", "10", "11", "12", "2", "3", "4", "5"]
        
        # --- NEW: Define valid continuous lab blocks ---
        self.CONTINUOUS_SLOTS = {
            1: [('9',), ('10',), ('11',), ('12',), ('2',), ('3',), ('4',), ('5',)], # <-- ADDED
            2: [('9', '10'), ('11', '12'), ('2', '3'), ('4', '5')], # 2-hour blocks
            3: [('9', '10', '11'), ('2', '3', '4')]  # 3-hour blocks
            # Add 4-hour blocks if needed, e.g., 4: [('9','10','11','12'), ('2','3','4','5')]
        }

        self.base_tt = pd.DataFrame(
            index=self.all_days,
            columns=self.all_times,
            dtype='string'
        ).fillna('0')

        # Individual timetables
        self.instructor_tt = {i: self.base_tt.copy() for i in self.instructors}
        self.sem_tt = {sem: self.base_tt.copy() for sem in self.courses.keys()}
        # --- NEW: Timetables for lab rooms ---
        self.lab_tt = {lab: self.base_tt.copy() for lab in self.lab_types}

        # Stored solutions for combined classes
        # --- REVISED: `combined_classes` stores slots by type ---
        self.combined_classes = {} # Format: { 'course_name': {'lab_slots': [], 'lec_slots': [] } }

    def shuffle_courses(self, courses_list):
        """
        Shuffle a list of courses randomly.
        """
        shuffled = courses_list[:]
        random.shuffle(shuffled)
        return shuffled

    def _apply_slots(self, slots_list, course_name_tag, instructor, sem, other_sem, lab_type):
        """
        Helper to apply a list of (day, time) tuples to all relevant timetables.
        """
        for day, time in slots_list:
            self.instructor_tt[instructor].loc[day, time] = course_name_tag
            self.sem_tt[sem].loc[day, time] = course_name_tag
            if other_sem:
                self.sem_tt[other_sem].loc[day, time] = course_name_tag
            # --- NEW: Apply to lab timetable if it's a lab slot ---
            if lab_type:
                self.lab_tt[lab_type].loc[day, time] = course_name_tag

    def _find_lab_slot(self, hours, course_name_tag, instructor, sem, other_sem, lab_type):
        """
        --- REVISED HELPER ---
        Finds one continuous block of `hours` for a lab.
        Returns a more detailed failure reason.
        """
        if hours == 0:
            return [], "OK"
        if hours not in self.CONTINUOUS_SLOTS:
            return [], f"Failed (Lab: No {hours}H blocks defined)"

        possible_days = self.all_days[:]
        random.shuffle(possible_days)
        
        clash_reasons = [] # Log specific reasons

        for day in possible_days:
            possible_blocks = self.CONTINUOUS_SLOTS[hours][:]
            random.shuffle(possible_blocks)
            
            for time_block in possible_blocks:
                # e.g., time_block = ('9', '10')
                clash_found = False
                slots_to_book = []
                
                for time in time_block:
                    slots_to_book.append((day, time))
                    
                    # --- Inlined clash check for detailed logging ---
                    if self.instructor_tt[instructor].loc[day, time] != '0':
                        clash_found = True
                        clash_reasons.append(f"Instructor '{instructor}' busy on {day} at {time}")
                        break
                    if self.sem_tt[sem].loc[day, time] != '0':
                        clash_found = True
                        clash_reasons.append(f"Semester '{sem}' busy on {day} at {time}")
                        break
                    if other_sem and self.sem_tt[other_sem].loc[day, time] != '0':
                        clash_found = True
                        clash_reasons.append(f"Combined Sem '{other_sem}' busy on {day} at {time}")
                        break
                    if lab_type and self.lab_tt[lab_type].loc[day, time] != '0':
                        clash_found = True
                        clash_reasons.append(f"Lab Room '{lab_type}' busy on {day} at {time}")
                        break
                    # --- End inlined check ---
                
                if not clash_found:
                    # Success! Found a lab slot
                    return slots_to_book, "OK"
            
        # If loop finishes, no slot was found.
        if clash_reasons:
            # Return the last logged reason as a sample of why it's failing
            return [], f"Failed (Lab: {clash_reasons[-1]})"
        else:
            # All blocks checked, no specific clash logged (e.g., all blocks full)
            return [], "Failed (Lab: No free blocks)"

    def _find_lecture_slots(self, num_lectures, course_name_tag, instructor, sem, other_sem, forbidden_days):
        """
        --- REVISED HELPER ---
        Finds `num_lectures` 1-hour slots, each on a different day.
        Returns a more detailed failure reason.
        """
        if num_lectures == 0:
            return [], "OK"
            
        found_slots = []
        days_used = set(forbidden_days) # Copy the set
        
        possible_slots = [(d, t) for d in self.all_days for t in self.all_times]
        random.shuffle(possible_slots)
        
        slots_checked = 0
        total_possible_slots = len(possible_slots)
        last_clash_reason = "No specific clash logged"

        for day, time in possible_slots:
            slots_checked += 1
            if day in days_used:
                continue # Already have a class on this day
                
            # --- Inlined clash check for detailed logging ---
            clash_reason = None
            if self.instructor_tt[instructor].loc[day, time] != '0':
                clash_reason = f"Instructor '{instructor}' busy on {day} at {time}"
            elif self.sem_tt[sem].loc[day, time] != '0':
                clash_reason = f"Semester '{sem}' busy on {day} at {time}"
            elif other_sem and self.sem_tt[other_sem].loc[day, time] != '0':
                clash_reason = f"Combined Sem '{other_sem}' busy on {day} at {time}"
            # No lab check for lectures
            # --- End inlined check ---

            if not clash_reason:
                # Found a free lecture slot!
                found_slots.append((day, time))
                days_used.add(day)
            else:
                last_clash_reason = clash_reason # Log the most recent clash
                
            if len(found_slots) == num_lectures:
                return found_slots, "OK"
                
        # If loop finishes, we failed.
        if len(found_slots) < num_lectures:
            return [], f"Failed (Lecture: Found {len(found_slots)}/{num_lectures}. Last clash: {last_clash_reason})"
        
        return [], f"Failed (Lecture: Found {len(found_slots)}/{num_lectures})" # Fallback

    def solve(self, sem):
        """
        --- NEW TWO-PASS SOLVER ---
        Solves the timetable for a given semester (sem).
        Pass 1: Allocate all labs (most constrained).
        Pass 2: Allocate all lectures (more flexible).
        """
        solution = [] # Stores final [(course, instructor, status, slots), ...]
        courses_to_schedule = self.shuffle_courses(self.courses[sem])
        
        # This dict will store intermediate results
        # { course_name: {'lab_slots': [], 'lec_slots': [], 'status': "", ...} }
        temp_solution_data = {}

        # --- PASS 1: SCHEDULE ALL LABS ---
        print(f"--- {sem}: PASS 1 (Labs) ---")
        for course in courses_to_schedule:
            course_name, lectures, lab_hours, instructor, combined_with, lab_type = course
            
            # --- Initialize data for this course ---
            course_name_tag = f"{course_name} ({sem})" # Tag for timetable
            other_sem = None
            if combined_with != 'nan' and combined_with:
                other_sem = sem[:sem.find('_')] + "_" + combined_with.lower()
                course_name_tag = f"{course_name} (Comb)" # Use a common tag
            
            temp_data = {
                'instructor': instructor,
                'sem': sem,
                'other_sem': other_sem,
                'lab_type': lab_type if (lab_type != 'nan' and lab_type) else None,
                'lab_hours': lab_hours,
                'lectures': lectures,
                'lab_slots': [],
                'lec_slots': [],
                'status': "Pending",
                'course_name_tag': course_name_tag
            }
            temp_solution_data[course_name] = temp_data
            
            # --- Check for combined classes ---
            if other_sem and course_name in self.combined_classes:
                # This course's lab was already scheduled by its partner
                temp_data['lab_slots'] = self.combined_classes[course_name]['lab_slots']
                temp_data['status'] = self.combined_classes[course_name]['status']
                print(f"  > '{course_name}' (Lab): Combined. Using partner's slots.")
                continue # Go to next course

            # --- Schedule the Lab ---
            if lab_hours > 0:
                lab_slots, status = self._find_lab_slot(
                    lab_hours, course_name_tag + "-LAB", instructor, sem, other_sem, temp_data['lab_type']
                )
                
                temp_data['lab_slots'] = lab_slots
                temp_data['status'] = status
                
                if status == "OK":
                    self._apply_slots(lab_slots, course_name_tag + "-LAB", instructor, sem, other_sem, temp_data['lab_type'])
                    print(f"  > '{course_name}' (Lab): OK {lab_slots}")
                    # Store for combined class
                    if other_sem:
                         self.combined_classes[course_name] = {'lab_slots': lab_slots, 'lec_slots': [], 'status': 'OK'}
                else:
                    print(f"  > '{course_name}' (Lab): {status}")
                    if other_sem:
                         self.combined_classes[course_name] = {'lab_slots': [], 'lec_slots': [], 'status': status}
            else:
                temp_data['status'] = "OK (No Lab)" # No lab to schedule
                if other_sem:
                    self.combined_classes[course_name] = {'lab_slots': [], 'lec_slots': [], 'status': 'OK (No Lab)'}

        # --- PASS 2: SCHEDULE ALL LECTURES ---
        print(f"--- {sem}: PASS 2 (Lectures) ---")
        for course_name, data in temp_solution_data.items():
            
            # If lab failed, don't bother with lectures
            if "Failed" in data['status']:
                print(f"  > '{course_name}' (Lec): Skipped (Lab failed)")
                continue
                
            # --- Check for combined classes ---
            if data['other_sem'] and course_name in self.combined_classes:
                # Check if partner already scheduled lectures
                if self.combined_classes[course_name]['lec_slots']:
                    data['lec_slots'] = self.combined_classes[course_name]['lec_slots']
                    # Don't update status, keep the lab status if it was OK
                    print(f"  > '{course_name}' (Lec): Combined. Using partner's slots.")
                    continue

            # --- Schedule Lectures ---
            if data['lectures'] > 0:
                # --- NEW: Don't schedule lectures on the same day as this course's lab ---
                forbidden_days = set()
                if data['lab_slots']:
                    forbidden_days.add(data['lab_slots'][0][0]) # Add the day of the lab
                
                lec_slots, status = self._find_lecture_slots(
                    data['lectures'], data['course_name_tag'] + "-LEC", 
                    data['instructor'], data['sem'], data['other_sem'],
                    forbidden_days
                )
                
                data['lec_slots'] = lec_slots
                
                if status == "OK":
                    self._apply_slots(lec_slots, data['course_name_tag'] + "-LEC", data['instructor'], data['sem'], data['other_sem'], None)
                    print(f"  > '{course_name}' (Lec): OK {lec_slots}")
                    # Store for combined class
                    if data['other_sem']:
                         self.combined_classes[course_name]['lec_slots'] = lec_slots
                         self.combined_classes[course_name]['status'] = "OK"
                else:
                    data['status'] = status # Overwrite "OK (No Lab)" with lecture failure
                    print(f"  > '{course_name}' (Lec): {status}")
                    if data['other_sem']:
                         self.combined_classes[course_name]['lec_slots'] = []
                         self.combined_classes[course_name]['status'] = status

        # --- FINAL PASS: Format Solution ---
        for course_name, data in temp_solution_data.items():
            all_slots = data['lab_slots'] + data['lec_slots']
            all_slots.sort() # Sort slots by day/time
            
            # Format slots nicely
            slots_str = ", ".join([f"{day[0:3]}-{t}" for day, t in all_slots]) if all_slots else "---"
            
            solution.append([
                course_name,
                data['instructor'],
                data['status'],
                slots_str
            ])

        return solution

# --- Main execution ---
Tk().withdraw()
print("Upload course allocation:")
path = askopenfilename(title="Select an Excel file", filetypes=[("Excel files", "*.xlsx")])

if not path:
    print("No file selected. Exiting.")
    exit()

try:
    data_preparer = DataPreparer(path)
except Exception as e:
    print(f"Error during data preparation: {e}")
    exit()

courses = data_preparer.get_courses()
instructors = data_preparer.get_instructors()
lab_types = data_preparer.get_lab_types() # --- NEW ---

if not courses:
    messagebox.showerror("Error", "No courses were loaded. Please check your Excel file format.")
    exit()

print("--- Data Loaded ---")
print(f"Instructors: {', '.join(instructors)}")
print(f"Lab Rooms: {', '.join(lab_types)}")
print(f"Semesters: {', '.join(courses.keys())}")
print("---------------------")


# --- Initialize Solver ---
solver = TimeTableSolver(instructors, courses, lab_types) # --- REVISED ---
all_solution = {}

# --- Solve for each semester ---
for i in courses.keys():
    solution = solver.solve(i)
    all_solution[i] = solution
    
# --- Prepare for Excel output ---
batch_dfs = {}
for batch, solutions in all_solution.items():
    # --- REVISED: Columns for new solution format ---
    df = pd.DataFrame(solutions, columns=["Course", "Instructor", "Status", "Assigned Slots"])
    batch_dfs[batch] = df

# Get all generated timetables
sem_tts = solver.sem_tt
instructor_tts = solver.instructor_tt
lab_tts = solver.lab_tt # --- NEW ---


def timetable_excel(file_name, all_dfs, tt_dict):
    """
    Saves multiple dataframes and timetables into sheets of a single Excel file.
    """
    try:
        wb = Workbook()
        del wb['Sheet'] # Remove default sheet
    except Exception as e:
        messagebox.showerror("Error", f"Could not create workbook: {e}")
        return

    # --- Write Solution Sheets (one per semester) ---
    for sheet_title, df in all_dfs.items():
        ws = wb.create_sheet(title=sheet_title[:30]) # Sheet name limit
        
        # Write headers
        ws.append(list(df.columns))
        
        # Write data
        for r_idx, row in enumerate(df.itertuples(index=False), start=2):
            for c_idx, value in enumerate(row, start=1):
                ws.cell(row=r_idx, column=c_idx, value=str(value)) # Convert all to string

    # --- Write Timetable Sheets ---
    for tt_title, tt_df in tt_dict.items():
        ws = wb.create_sheet(title=tt_title[:30])
        
        # Write index (Days)
        ws.cell(row=1, column=1, value="Day/Time")
        for r_idx, day in enumerate(tt_df.index, start=2):
            ws.cell(row=r_idx, column=1, value=day)
            
        # Write columns (Times)
        for c_idx, time in enumerate(tt_df.columns, start=2):
            ws.cell(row=1, column=c_idx, value=time)
            
        # Write data
        for r_idx, row in enumerate(tt_df.values, start=2):
            for c_idx, value in enumerate(row, start=2):
                ws.cell(row=r_idx, column=c_idx, value=value if value != '0' else "")

    try:
        wb.save(file_name)
        messagebox.showinfo("Success", f"Time Table saved successfully as {file_name}.")
        print(f"Time Table saved successfully as {file_name}.")
    except Exception as e:
        messagebox.showerror("Error", f"Failed to save file '{file_name}'. Is it open? Error: {e}")

# --- Save to Excel ---
root = tk.Tk()
root.withdraw()
file_name = simpledialog.askstring("Save File", "Enter the name for the Excel file (without extension):")

if file_name:
    file_name = file_name.strip() + ".xlsx"
    
    # --- NEW: Combine all timetables into one dictionary for saving ---
    all_timetables = {}
    
    # Add Semester timetables
    for sem_name, tt in sem_tts.items():
        all_timetables[f"TT-Sem-{sem_name}"] = tt
        
    # Add Instructor timetables
    for inst_name, tt in instructor_tts.items():
        all_timetables[f"TT-Inst-{inst_name}"] = tt
        
    # Add Lab timetables
    for lab_name, tt in lab_tts.items():
        all_timetables[f"TT-Lab-{lab_name}"] = tt

    timetable_excel(file_name, batch_dfs, all_timetables)
else:
    messagebox.showwarning("Warning", "No file name provided. Operation cancelled.")
    print("Operation cancelled.")


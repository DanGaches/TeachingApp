import streamlit as st
from docx import Document
import os

# -------------------------------
# Paths
# -------------------------------
TEMPLATE_TPR = "templates/(TPR) Trainee Progress Record.docx"
TEMPLATE_OBS = "templates/NIoT ITE Trainee Observation of other teachers 2025-26.docx"
OUTPUT_FOLDER = "filled_forms"

os.makedirs(OUTPUT_FOLDER, exist_ok=True)

# -------------------------------
# Function to fill placeholders
# -------------------------------
def fill_docx(template_path, replacements, output_path):
    doc = Document(template_path)

    # Replace in paragraphs
    for p in doc.paragraphs:
        # Replace all placeholders
        for key, val in replacements.items():
            if key in p.text:
                p.text = p.text.replace(key, val)

    # Replace in tables
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for key, val in replacements.items():
                    if key in cell.text:
                        cell.text = cell.text.replace(key, val)

    doc.save(output_path)

# -------------------------------
# Streamlit UI
# -------------------------------
st.title("Weekly Teacher Form Filler")

# Select Form
form_type = st.radio("Select Form to Fill:", ["Trainee Progress Record", "Observation of Other Teachers"])

# Term and Week
term = st.text_input("Term (e.g., 1):", value="1")
week = st.text_input("Week number:", value="1")

# -------------------------------
# Input Fields (common)
# -------------------------------
teacher = st.text_input("Teacher Name")
date = st.text_input("Date (dd/mm/yyyy)")
lesson_topic = st.text_input("Lesson Topic / Title")
teaching_group = st.text_input("Teaching Group")
lesson_objectives = st.text_area("Lesson Objective(s)")

# -------------------------------
# Form-specific fields
# -------------------------------
if form_type == "Trainee Progress Record":
    review = st.text_area("Review / Previous learning to revisit")

    # Lesson Questions
    where_are_the_learners_starting_from = st.text_area("1. Where are the learners starting from?")
    where_do_i_want_them_to_get_to = st.text_area("2. Where do I want them to get to by the end of the lesson?")
    core_knowledge = st.text_area("3. What is the core knowledge that I will assess in the lesson?")
    core_checkpoints = st.text_area("How will I know if learners have grasped the core knowledge? (Checkpoints)")
    likely_misconceptions = st.text_area("4. What are the likely misconceptions?")
    misconception_check = st.text_area("How will I find out the learners’ misconceptions?")
    vocabulary = st.text_area("5. Tier 2 and Tier 3 vocabulary / key words")
    focus_actions = st.text_area("Focus: Action steps from mentor meeting")

    # Part II – Lesson Sequence (Teacher side)
    lesson_time = st.text_input("Lesson time (be specific)")
    teacher_input = st.text_area("Teacher – What will you say and do")
    introduction = st.text_area("Teacher – Introduction or Hook")
    lesson_input = st.text_area("Teacher – Lesson input / modelling / assessment")
    checkpoint_1 = st.text_input("Teacher – Checkpoint 1")
    checkpoint_2 = st.text_input("Teacher – Checkpoint 2")
    checkpoint_3 = st.text_input("Teacher – Checkpoint 3 (optional)")
    plenary = st.text_area("Teacher – Plenary")

    # Part II – Lesson Sequence (Learners side)
    learners_entrance = st.text_area("Learners – Entrance to the lesson / retrieval practice")
    learners_introduction = st.text_area("Learners – Introduction / Hook")
    learners_lesson_input = st.text_area("Learners – Lesson input / modelling / assessment")
    learners_checkpoint_1 = st.text_input("Learners – Checkpoint 1")
    learners_checkpoint_2 = st.text_input("Learners – Checkpoint 2")
    learners_checkpoint_3 = st.text_input("Learners – Checkpoint 3 (optional)")
    learners_plenary = st.text_area("Learners – Plenary")

    # Part III – Lesson Evaluation
    final_comments = st.text_area("Final comments")
    actions_achieved = st.text_area("My action steps were achieved by...")
    if_teaching_again = st.text_area("If I were teaching this lesson again I would...")
    next_lesson = st.text_area("In my next lesson I will...")
    teacher_instructions = st.text_area("Teacher instructions questions / reflection")
    learners_actions = st.text_area("Learners' actions questions / reflection")

else:
    year_group = st.text_input("Year Group / Subject")
    class_name = st.text_input("Class")
    areas_focus = st.text_area("Areas of Focus (max 2)")
    strategies = st.text_area("Strategies used by the teacher")
    outcomes = st.text_area("Learner outcomes / responses")
    other_comments = st.text_area("Any other comments")

# -------------------------------
# Generate Button
# -------------------------------
if st.button("Generate Form"):

    if form_type == "Trainee Progress Record":
        replacements = {
            "{{teacher}}": teacher,
            "{{date}}": date,
            "{{lesson_topic}}": lesson_topic,
            "{{lesson_objectives}}": lesson_objectives,
            "{{review}}": review,
            "{{Where_are_the_learners_starting_from}}": where_are_the_learners_starting_from,
            "{{Where_do_I_want_them_to_get_to_by_the_end_of_the_lesson?}}": where_do_i_want_them_to_get_to,
            "{{core_knowledge}}": core_knowledge,
            "{{core_checkpoints}}": core_checkpoints,
            "{{likely_misconceptions}}": likely_misconceptions,
            "{{misconception_check}}": misconception_check,
            "{{vocabulary}}": vocabulary,
            "{{focus_actions}}": focus_actions,
            "{{teaching_group}}": teaching_group,
            "{{lesson_time}}": lesson_time,
            "{{teacher_input}}": teacher_input,
            "{{introduction}}": introduction,
            "{{lesson_input}}": lesson_input,
            "{{checkpoint_1}}": checkpoint_1,
            "{{checkpoint_2}}": checkpoint_2,
            "{{checkpoint_3}}": checkpoint_3,
            "{{plenary}}": plenary,
            "{{learners_entrance}}": learners_entrance,
            "{{learners_introduction}}": learners_introduction,
            "{{learners_lesson_input}}": learners_lesson_input,
            "{{learners_checkpoint_1}}": learners_checkpoint_1,
            "{{learners_checkpoint_2}}": learners_checkpoint_2,
            "{{learners_checkpoint_3}}": learners_checkpoint_3,
            "{{learners_plenary}}": learners_plenary,
            "{{final_comments}}": final_comments,
            "{{actions_achieved}}": actions_achieved,
            "{{if_teaching_again}}": if_teaching_again,
            "{{next_lesson}}": next_lesson,
            "{{teacher_instructions}}": teacher_instructions,
            "{{learners_actions}}": learners_actions,
            "{{term}}": term,
            "{{week}}": week
        }

        output_filename = f"T{term} Wk {week} - (TPR) Trainee Progress Record.docx"
        template_path = TEMPLATE_TPR

    else:
        replacements = {
            "{{teacher}}": teacher,
            "{{date}}": date,
            "{{lesson_topic}}": lesson_topic,
            "{{year_group}}": year_group,
            "{{class_name}}": class_name,
            "{{areas_focus}}": areas_focus,
            "{{strategies}}": strategies,
            "{{outcomes}}": outcomes,
            "{{other_comments}}": other_comments,
            "{{term}}": term,
            "{{week}}": week
        }

        output_path = os.path.join(OUTPUT_FOLDER, output_filename)

# Fill the Word template
fill_docx(template_path, replacements, output_path)

# Success message
st.success(f"Form saved as {output_filename} in {OUTPUT_FOLDER}")
st.write("You can now open the Word document to view or print it.")

# -------------------------------
# Download button for the user
# -------------------------------
with open(output_path, "rb") as file:
    st.download_button(
        label="Download Filled Form",
        data=file,
        file_name=output_filename,
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    )


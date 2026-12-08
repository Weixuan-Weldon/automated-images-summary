from pathlib import Path
import os
from tkinter import Tk, filedialog
from docx import Document
from docx.shared import Inches, Pt, RGBColor

# classification table：heading1 → heading2 → folder name（heading3）。
CLASSIFICATION = {
    'Chapter1 Cardiovascular & Heart Rate Metrics': {
        '1.1 General & Percentile HR': [
            'avg_hr', 'median_hr', 'max_hr',
            'range_hr', 'std_hr', 'cv_hr',
            'p25_hr', 'p50_hr', 'p75_hr',
            'p90_hr', 'p95_hr',
        ],
        '1.2 Diurnal HR, Recovery & HR Variability': [
            'daytime_mean_hr', 'nighttime_mean_hr', 'day_night_hr_contrast',
            'hr_recovery_1min', 'hr_recovery_2min', 'RMSSD_fitbit_preprocess',
        ],
    },
    'Chapter2 Resting Heart Rate & Sub-States': {
        '2.1 Awakening rhr': [
            'rhr_min', 'rhr_min_awake', 'rhr_min_inactive',
            'rhr_min_inactive_awake', 'rhr_lowest5', 'rhr_lowest5_awake',
            'rhr_lowest5_inactive', 'rhr_lowest5_inactive_awake', 'rhr_5p',
            'rhr_5p_awake', 'rhr_5p_inactive', 'rhr_5p_inactive_awake',
            'rhr_10p', 'rhr_10p_awake', 'rhr_10p_inactive',
            'rhr_10p_inactive_awake', 'rhr_hourly_min_avg', 'rhr_hourly_min_avg_awake',
            'rhr_hourly_min_avg_inactive', 'rhr_hourly_min_avg_inactive_awake', 'rhr_first_hour_min',
            'rhr_first_hour_min_awake', 'rhr_first_hour_min_inactive', 'rhr_first_hour_min_inactive_awake',
        ],
        '2.2 Sleep-Stage Specific RHR': [
            'rhr_avghr_sleep', 'rhr_avghr_deepsleep', 'rhr_avghr_lightsleep',
            'rhr_avghr_remsleep', 'rhr_avghr_wakesleep',
        ],
    },
    'Chapter3 Physical Activity, Exertion & Energy': {
        '3.1 Activity Bouts': [
            'activity_bout_avg_hr', 'activity_bout_calories', 'activity_bout_count',
            'activity_bout_max_hr', 'activity_bout_min_hr', 'activity_bout_minutes',
            'activity_bout_std_hr',
        ],
        '3.2 MVPA Bouts & Rolling': [
            'mvpa_bout_calories', 'mvpa_bout_count', 'mvpa_bout_max_hr',
            'mvpa_bout_min_hr', 'mvpa_bout_minutes', 'mvpa_bout_std_hr',
            'rolling_7day_mvpa_minutes',
        ],
        '3.3 Sedentary Bouts': [
            'sedentary_bout_avg_hr', 'sedentary_bout_calories', 'sedentary_bout_count',
            'sedentary_bout_max_hr', 'sedentary_bout_min_hr', 'sedentary_bout_minutes',
            'sedentary_bout_std_hr',
        ],
        '3.4 Steps, Cadence & Elevation': [
            'total_steps', 'Steps_fitbit_preprocess', 'peak_1min_cadence',
            'peak_10min_cadence', 'peak_30min_cadence', 'peak_60min_cadence',
            'total_distance_km', 'total_distance_miles', 'total_elevation_ft',
            'total_elevation_m', 'total_floors',
        ],
        '3.5 Energy Expenditure & Active Zones': [
            'total_amr', 'total_bmr', 'total_calories',
            'total_calories_hiking_stairs', 'total_calories_walk_run', 'total_met_minutes',
            'pct_time_az0', 'pct_time_az1', 'pct_time_az2',
            'pct_time_az3', 'pct_time_az4', 'pct_time_az5',
            'total_time_az0', 'total_time_az1', 'total_time_az2',
            'total_time_az3', 'total_time_az4', 'total_time_az5',
        ],
    },
    'Chapter4 Sleep Architecture & Quality': {
        '4.1 Sleep Duration & Timing': [
            'total_minutes_asleep', 'total_minutes_awake', 'total_minutes_after_wakeup',
            'total_minutes_to_fall_asleep', 'total_sleep_duration_min', 'total_sleep_counts',
            'total_time_in_bed', 'duration_of_longest_sleep',
        ],
        '4.2 Sleep Stages & Summary Counts/Minutes': [
            'deep_sleep_pct_of_longest_sleep', 'light_sleep_pct_of_longest_sleep', 'rem_sleep_pct_of_longest_sleep',
            'rem_latency_of_longest_sleep', 'total_summary_asleep_count', 'total_summary_asleep_minutes',
            'total_summary_awake_count', 'total_summary_awake_minutes', 'total_summary_deep_count',
            'total_summary_deep_minutes', 'total_summary_light_count', 'total_summary_light_minutes',
            'total_summary_rem_count', 'total_summary_rem_minutes', 'total_summary_restless_count',
            'total_summary_restless_minutes', 'total_summary_wake_count', 'total_summary_wake_minutes',
        ],
        '4.3 Sleep Quality & Disruption': [
            'efficiency_of_longest_sleep', 'arousal_index_of_longest_sleep', 'awakenings_in_longest_sleep',
            'waso_of_longest_sleep', 'wake_sleep_pct_of_longest_sleep',
        ],
    },
    'Chapter5 Primary Clinical Outcome': {
        '5.1 Weight': [
            'weight_lb',
        ],
    },
}

# selection for main folder and output location
window = Tk()
window.withdraw()
source = filedialog.askdirectory(title='Please select the folder to process')
if not source:
    window.destroy()
    raise SystemExit
source = Path(source)
output = filedialog.asksaveasfilename(
    title='保存 Word 文档', initialdir=str(source.parent),
    initialfile=f'{source.name} picture summary.docx', defaultextension='.docx',
    filetypes=[('Word 文档', '*.docx')])
window.destroy()
if not output:
    raise SystemExit

# set formatting for three levels of headings
doc = Document()
section = doc.sections[0]
max_width = section.page_width - section.left_margin - section.right_margin
max_height = Inches(6)
for level, size in enumerate((18, 16, 14), 1):
    style = doc.styles[f'Heading {level}']
    style.font.size = Pt(size)
    style.font.bold = True
    style.font.color.rgb = RGBColor(0, 0, 0)

# insert each png image from the folder to Word
for chapter, categories in CLASSIFICATION.items():
    doc.add_heading(chapter, level=1)
    for category, names in categories.items():
        doc.add_heading(category, level=2)
        for name in names:
            images = [p for p in (source / name).glob('*')
                      if p.is_file() and p.suffix.lower() == '.png']
            title = name if images else name + ' (No any picture)'
            heading = doc.add_heading(title, level=3)
            heading.paragraph_format.keep_with_next = bool(images)
            for image in images:
                picture = doc.add_picture(str(image))
                width, height = picture.width, picture.height
                scale = min(max_width / width, max_height / height, 1)
                picture.width = int(width * scale)
                picture.height = int(height * scale)

doc.save(output)
print(f'finished：{output}')
os.startfile(output)  # Windows：open the generated file

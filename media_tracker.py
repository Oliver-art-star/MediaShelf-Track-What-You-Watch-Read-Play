"""
Program Description:
This is an upgraded console-based tracking application for personal media libraries 
(books, games, anime). It moves beyond basic text files to integrate professional 
Excel generation and dynamic data visualization with charts.

Key Features and Functions:
1. Excel Database Integration (openpyxl): Data is loaded from and saved directly to 
   an Excel spreadsheet (library.xlsx). The sheet features styled headers, frozen panes 
   for scrolling, custom column dimensions, and conditional row coloring based on media type.
2. Complete Data Management: Standard CRUD operations including adding new records, displaying 
   truncated summary tables, searching by title substrings, and filtering by metadata.
3. Interactive Editing: Modifying record status, ratings (1-10), or custom comments via 
   index lookup with robust exception handling.
4. Professional Data Visualization (matplotlib): The application parses records to compile 
   statistical metrics and generates an advanced 3-chart summary dashboard panel saved 
   as a dark-themed PNG image file (stats.png).
"""

import os
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import matplotlib.pyplot as plt

# Database and configuration constants
FILENAME = "library.xlsx"
VALID_TYPES = ["book", "game", "anime"]
VALID_STATUSES = ["planned", "in progress", "completed", "dropped"]

# Hex codes for Excel spreadsheet styling
HEADER_COLOR = "2C3E50"
TYPE_COLORS = {
    "book": "AED6F1",
    "game": "A9DFBF",
    "anime": "F9E79F",
}


# ==========================================
# EXCEL SPREADSHEET I/O BLOCK
# ==========================================

def load_library():
    """Reads workbook records from Excel, converting them back into active dictionaries"""
    if not os.path.exists(FILENAME):
        return []

    wb = openpyxl.load_workbook(FILENAME)
    ws = wb.active
    library_list = []

    # Iterating through spreadsheet skipping row 1 (header elements)
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] is None:
            continue

        item = {
            "title": str(row[0]),
            "type": str(row[1]),
            "status": str(row[2]),
            "rating": str(row[3]) if row[3] is not None else "",
            "notes": str(row[4]) if row[4] is not None else "",
        }
        library_list.append(item)

    return library_list


def save_library(library_list):
    """Generates an engineered Excel sheet using styling features and type-based coloring"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Library"

    # --- Header Formatting Config ---
    headers = ["Title", "Type", "Status", "Rating", "Notes"]
    header_font = Font(bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill("solid", fgColor=HEADER_COLOR)

    # Custom cell borders setup
    thin_side = Side(style="thin", color="CCCCCC")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    # Committing customized header row to sheet
    for col_idx, text in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_idx, value=text)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")
        cell.border = cell_border

    # --- Data Population & Formatting Config ---
    for row_idx, item in enumerate(library_list, 2):
        row_values = [
            item["title"],
            item["type"],
            item["status"],
            int(item["rating"]) if item["rating"] else None,
            item["notes"],
        ]

        # Row color mapping according to the media categorical assignment
        row_fill = PatternFill("solid", fgColor=TYPE_COLORS.get(item["type"], "FFFFFF"))

        for col_idx, value in enumerate(row_values, 1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.fill = row_fill
            cell.border = cell_border
            cell.alignment = Alignment(horizontal="left")

    # Hardcoding layout tracking space across explicit column dimensions
    column_widths = [32, 10, 14, 8, 40]
    for idx, width in enumerate(column_widths, 1):
        ws.column_dimensions[get_column_letter(idx)].width = width

    # Lock header row down during vertical user scrolling operations
    ws.freeze_panes = "A2"

    wb.save(FILENAME)


# ==========================================
# DATA INGESTION AND VIEW OPERATIONS
# ==========================================

def add_item(library_list):
    """Appends validated user media records to the core database array"""
    print("\n=== Add New Item ===")

    title = input("Title: ").strip()
    if not title:
        print("Error: Title tracking value cannot be empty.")
        return

    print(f"Type options: {', '.join(VALID_TYPES)}")
    media_type = input("Type: ").strip().lower()
    if media_type not in VALID_TYPES:
        print(f"Error: Unknown category. Select from: {', '.join(VALID_TYPES)}")
        return

    print(f"Status options: {', '.join(VALID_STATUSES)}")
    status = input("Status: ").strip().lower()
    if status not in VALID_STATUSES:
        print(f"Error: Unknown state. Select from: {', '.join(VALID_STATUSES)}")
        return

    rating_input = input("Rating (1-10, or leave blank): ").strip()
    if rating_input == "":
        rating = ""
    else:
        if rating_input.isdigit() and 1 <= int(rating_input) <= 10:
            rating = rating_input
        else:
            print("Error: Input out of bounds. Score must be between 1 and 10.")
            return

    notes = input("Notes (optional): ").strip()

    library_list.append({
        "title": title,
        "type": media_type,
        "status": status,
        "rating": rating,
        "notes": notes,
    })

    save_library(library_list)
    print(f"Successfully tracked: '{title}'!")


def view_library(library_list, items_to_show=None):
    """Outputs a clean, structured preview table of targeted tracker items"""
    if items_to_show is None:
        items_to_show = library_list

    if not items_to_show:
        print("\n[Database contains no matching records]")
        return

    print()
    print(f"{'No.':<4} {'TITLE':<30} {'TYPE':<8} {'STATUS':<14} {'RATING':<7} NOTES")
    print("-" * 80)

    for index, item in enumerate(items_to_show, 1):
        display_rating = item["rating"] if item["rating"] else "-"

        # Enforcing boundary limits for display width on note text strings
        display_notes = item["notes"]
        if len(display_notes) > 28:
            display_notes = display_notes[:28] + "..."

        print(
            f"{index:<4} {item['title']:<30} {item['type']:<8} {item['status']:<14} {display_rating:<7} {display_notes}")


# ==========================================
# RECORD SEARCH AND UPDATE SUBSYSTEMS
# ==========================================

def search_filter(library_list):
    """Engine interface for filtering lists via exact match or substring parsing"""
    print("\n=== Search / Filter System ===")
    print("1. Search text queries within Title records")
    print("2. Filter records targeting Media Type")
    print("3. Filter records targeting Progress Status")
    selection = input("Choose selection: ").strip()

    search_matches = []

    if selection == "1":
        query = input("Enter search keyword: ").strip().lower()
        for item in library_list:
            if query in item["title"].lower():
                search_matches.append(item)

    elif selection == "2":
        print(f"Target types: {', '.join(VALID_TYPES)}")
        target_type = input("Filter type: ").strip().lower()
        for item in library_list:
            if item["type"] == target_type:
                search_matches.append(item)

    elif selection == "3":
        print(f"Target statuses: {', '.join(VALID_STATUSES)}")
        target_status = input("Filter status: ").strip().lower()
        for item in library_list:
            if item["status"] == target_status:
                search_matches.append(item)
    else:
        print("Selection index out of bounds.")
        return

    print(f"\nExecution returned {len(search_matches)} result(s):")
    view_library(library_list, search_matches)


def update_item(library_list):
    """Modifies properties of existing records and syncs modifications to disk"""
    if not library_list:
        print("\nAction cancelled: Active spreadsheet is empty.")
        return

    view_library(library_list)
    print()

    try:
        target_index = int(input("Enter index number to patch update: ")) - 1
    except ValueError:
        print("Error: Input argument must be standard numerical integers.")
        return

    if target_index < 0 or target_index >= len(library_list):
        print("Error: Numerical argument falls outside current collection bounds.")
        return

    selected_item = library_list[target_index]
    print(f"\nUpdating Record: '{selected_item['title']}' (Leave entry blank to retain current state)")

    # Status patching logic
    updated_status = input(f"Status [{selected_item['status']}]: ").strip().lower()
    if updated_status != "":
        if updated_status in VALID_STATUSES:
            selected_item["status"] = updated_status
        else:
            print("Syntax mismatch: Retaining default state assignment.")

    # Rating patching logic
    updated_rating = input(f"Rating [{selected_item['rating'] or 'none'}]: ").strip()
    if updated_rating != "":
        if updated_rating.isdigit() and 1 <= int(updated_rating) <= 10:
            selected_item["rating"] = updated_rating
        else:
            print("Syntax mismatch: Retaining default state assignment.")

    # Notes patching logic
    updated_notes = input(f"Notes [{selected_item['notes'] or 'none'}]: ").strip()
    if updated_notes != "":
        selected_item["notes"] = updated_notes

    save_library(library_list)
    print("Changes synced successfully!")


# ==========================================
# ADVANCED STATISTICS & VISUALIZATION
# ==========================================

def show_stats(library_list):
    """Compiles basic console readouts before spinning up graphical render procedures"""
    if not library_list:
        print("\nCalculations halted: Dataset empty.")
        return

    print("\n--- Summary Performance Evaluation ---")

    for category in VALID_TYPES:
        category_set = []
        finished_subset = []
        for item in library_list:
            if item["type"] == category:
                category_set.append(item)
                if item["status"] == "completed":
                    finished_subset.append(item)
        print(
            f" {category.capitalize():<8} Total items tracked: {len(category_set):<4} Done records: {len(finished_subset)}")

    rated_subset = [item for item in library_list if item["rating"]]
    if rated_subset:
        calculated_average = sum(int(item["rating"]) for item in rated_subset) / len(rated_subset)
        print(f"\nGlobal Score Mean: {calculated_average:.1f} / 10 (Derived from {len(rated_subset)} rated entries)")

    # Triggering automated charts plotting sub-pipeline
    generate_charts(library_list)
    print("\nSystem has generated updated graphs inside 'stats.png'!")


def generate_charts(library_list):
    """Assembles a dashboard view containing multiple subplots with dark styling"""
    # Structuring clean layout frame with dark hex background configurations
    fig, axes = plt.subplots(1, 3, figsize=(15, 5))
    fig.patch.set_facecolor("#1e1e2e")

    # Applying a standardized theme environment profile across all available subplots
    for ax in axes:
        ax.set_facecolor("#2a2a3e")
        ax.tick_params(colors="white")
        for edge_spine in ax.spines.values():
            edge_spine.set_edgecolor("#555577")

    # Theme palette map assignment array
    color_palette = ["#7eb8f7", "#f7a072", "#a8d8a8", "#f9c74f"]

    # --- Subplot 1: Categorical Bar Distribution Profile ---
    type_volume_data = []
    for category in VALID_TYPES:
        matching_count = 0
        for item in library_list:
            if item["type"] == category:
                matching_count += 1
        type_volume_data.append(matching_count)

    rendered_bars = axes[0].bar(VALID_TYPES, type_volume_data, color=color_palette[:3], edgecolor="#1e1e2e",
                                linewidth=1.5)
    axes[0].set_title("Items by Type Distribution", color="white", fontsize=12, pad=10)
    axes[0].set_ylabel("Total Counts", color="white")

    # Printing numerical metric values directly on top of bar geometries
    for bar in rendered_bars:
        height_val = bar.get_height()
        if height_val > 0:
            axes[0].text(
                bar.get_x() + bar.get_width() / 2,
                height_val + 0.1,
                str(height_val),
                ha="center", color="white", fontsize=10
            )

    # --- Subplot 2: Status Composition (Pie Chart) ---
    status_frequency_map = {}
    for item in library_list:
        state_key = item["status"]
        if state_key not in status_frequency_map:
            status_frequency_map[state_key] = 1
        else:
            status_frequency_map[state_key] += 1

    if status_frequency_map:
        dict_labels = list(status_frequency_map.keys())
        dict_sizes = list(status_frequency_map.values())

        pie_wedges, label_texts, percentage_texts = axes[1].pie(
            dict_sizes,
            labels=dict_labels,
            autopct="%1.0f%%",
            colors=color_palette,
            startangle=140,
            wedgeprops={"edgecolor": "#1e1e2e", "linewidth": 1.5}
        )
        # Enforcing white labeling profiles over graphical overlay zones
        for text in label_texts + percentage_texts:
            text.set_color("white")
        axes[1].set_title("Operational Status Breakdown", color="white", fontsize=12, pad=10)

    # --- Subplot 3: Evaluation Metrics (Horizontal Bars) ---
    calculated_means = []
    for category in VALID_TYPES:
        scores_extracted = []
        for item in library_list:
            if item["type"] == category and item["rating"]:
                scores_extracted.append(int(item["rating"]))

        calculated_means.append(sum(scores_extracted) / len(scores_extracted) if scores_extracted else 0)

    horizontal_bars = axes[2].barh(VALID_TYPES, calculated_means, color=color_palette[:3], edgecolor="#1e1e2e",
                                   linewidth=1.5)
    axes[2].set_title("Average Score Rating by Type", color="white", fontsize=12, pad=10)
    axes[2].set_xlabel("Evaluation Index Metric Scale (0-10)", color="white")
    axes[2].set_xlim(0, 10)

    # Mapping score index readouts alongside horizontal geometry baselines
    for bar in horizontal_bars:
        width_val = bar.get_width()
        if width_val > 0:
            axes[2].text(
                width_val + 0.15,
                bar.get_y() + bar.get_height() / 2,
                f"{width_val:.1f}",
                va="center", color="white", fontsize=10
            )

    # Output postprocessing configurations
    plt.suptitle("Media Library Performance Analytics Panel", color="white", fontsize=14, fontweight="bold", y=1.02)
    plt.tight_layout()
    plt.savefig("stats.png", dpi=150, bbox_inches="tight", facecolor=fig.get_facecolor())
    plt.close()


# ==========================================
# EXECUTABLE ORCHESTRATION LOOP
# ==========================================

def main():
    # Load working data arrays directly inside memory registers on startup
    runtime_library_cache = load_library()

    print("=" * 40)
    print("      ENTERPRISE MEDIA TRACKER PRO")
    print("=" * 40)

    while True:
        print("\n--- SYSTEM CONTROL INDEX ---")
        print("1. Inject new tracking record")
        print("2. Display collection ledger")
        print("3. Query records using search filters")
        print("4. Update historical row record data")
        print("5. Process execution statistics & charts")
        print("6. Terminate session runtime")

        user_selection = input("\nSelect system task index (1-6): ").strip()

        if user_selection == "1":
            add_item(runtime_library_cache)
        elif user_selection == "2":
            view_library(runtime_library_cache)
        elif user_selection == "3":
            search_filter(runtime_library_cache)
        elif user_selection == "4":
            update_item(runtime_library_cache)
        elif user_selection == "5":
            show_stats(runtime_library_cache)
        elif user_selection == "6":
            print("\nSession shutdown initialized. Resource safe. Goodbye!")
            break
        else:
            print("System Alert: Selection out of bounds. Please input numerical choices from 1 to 6.")


if __name__ == "__main__":
    main()
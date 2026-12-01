"""
Hiking Club Statistics Dashboard

Lets a hiking club upload an Excel file and compare statistics
between individual locations or predefined areas of locations.
"""

import os
import tkinter as tk
from tkinter import filedialog, messagebox

import matplotlib
matplotlib.use("TkAgg")

from matplotlib.figure import Figure
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.backends.backend_pdf import PdfPages

import pandas as pd

import ttkbootstrap as ttk
from ttkbootstrap import Style
from ttkbootstrap.constants import PRIMARY, OUTLINE
# Maximum number of locations and/or areas shown in one chart.
# Start small so the chart remains readable; increase later if needed.
MAX_SELECTED_ENTRIES = 5

# Maps the exact Excel column name to the English label shown in the UI.
# Maps internal DataFrame column names to the English labels
# shown in the user interface.
AVAILABLE_METRICS = {
    "total_hikes": "Anzahl an Wanderungen",
    "total_km": "Anzahl gewanderte km",
    "total_participants": "Gesamtzahl an Teilnehmern",
    "hiking_leaders": "Wanderführer",
    "certified_hiking_leaders": "Zertifizierte Wanderführer",
}


class HikingClubDashboard(tk.Tk):
    """Main application window for the hiking-club statistics dashboard."""

    def __init__(self):
        super().__init__()

        # Stores diagrams the user has saved for a combined PDF export.
        # Each item contains the Matplotlib figure and the settings used to create it.
        self.saved_diagrams = []

        self.title("OWK Statistikbuilder")
        self.geometry("1250x780")
        self.minsize(1050, 680)

        # Apply the visual style before creating any widgets.
        self.apply_application_style()

        # Path to the Excel file selected by the user.
        self.excel_file_path = None

        # DataFrame containing the loaded Excel data.
        # It will be created in load_excel_data().
        self.data = None

        # Currently displayed Matplotlib figure and canvas.
        self.current_figure = None
        self.current_canvas = None

        # Maps a location or area name to its BooleanVar.
        # Example: {"Alpine Village": BooleanVar, "Region A": BooleanVar}
        self.location_variables = {}
        self.area_variables = {}

        # Prevents recursive updates while enforcing the selection limit.
        self.updating_selection = False

        self.create_widgets()
    def apply_application_style(self):
        """
        Apply a modern, clean ttkbootstrap theme.

        'flatly' provides a flat, professional light theme.
        """

        # Create the ttkbootstrap style and select the theme.
        style = Style(theme="flatly")

        # Store the style in case you want to customize it later.
        self.style = style

        # Use a soft neutral background for the main window.
        self.configure(background="#F7F8F7")

    def create_widgets(self):
        """
        Create the main application layout.

        The left-hand control panel scrolls independently.
        The right-hand diagram panel remains fixed and fills the
        remaining available space.
        """

        # Outer container with padding around the entire interface.
        outer_frame = ttk.Frame(
            self,
            padding=(24, 20, 24, 20)
        )
        outer_frame.pack(
            fill=tk.BOTH,
            expand=True
        )

        # Application title.
        ttk.Label(
            outer_frame,
            text="OWK Wanderstatistik",
            style="Title.TLabel"
        ).pack(
            anchor=tk.W,
            pady=(0, 20)
        )

        # Main horizontal container:
        # scrollable controls on the left, fixed diagram on the right.
        main_frame = ttk.Frame(outer_frame)
        main_frame.pack(
            fill=tk.BOTH,
            expand=True
        )

                # -----------------------------------------------------------
        # LEFT SIDE: scrollable control panel
        # -----------------------------------------------------------

        # This frame holds the Canvas and its scrollbar.
        control_container = ttk.Frame(main_frame)
        control_container.pack(
            side=tk.LEFT,
            fill=tk.Y,
            padx=(0, 20)
        )

        # The Canvas is the scrollable area.
        # It has a fixed width so it does not take space from the chart.
        self.control_canvas = tk.Canvas(
            control_container,
            highlightthickness=0,
            background="#F7F8F7",
            width=380
        )
        self.control_canvas.pack(
            side=tk.LEFT,
            fill=tk.Y,
            expand=False
        )

        # Vertical scrollbar for the control panel.
        control_scrollbar = ttk.Scrollbar(
            control_container,
            orient=tk.VERTICAL,
            command=self.control_canvas.yview
        )
        control_scrollbar.pack(
            side=tk.RIGHT,
            fill=tk.Y
        )

        # Connect the scrollbar to the Canvas.
        self.control_canvas.configure(
            yscrollcommand=control_scrollbar.set
        )

        # This frame contains all controls:
        # upload, dropdowns, checkboxes, and action buttons.
        control_panel = ttk.Frame(
            self.control_canvas,
            padding=(0, 0, 12, 0)
        )
        control_panel.pack(
            fill=tk.BOTH,
            expand=True
        )

        # Store the Canvas item ID for the control panel.
        # We need this ID to change its width when the window changes.
        self.control_panel_window_id = self.control_canvas.create_window(
            (0, 0),
            window=control_panel,
            anchor=tk.NW
        )

        # Update the Canvas scroll area whenever the controls change size.
        # This is necessary because checkboxes are created after
        # an Excel file is loaded.
        control_panel.bind(
            "<Configure>",
            lambda event: self.control_canvas.configure(
                scrollregion=self.control_canvas.bbox("all")
            )
        )

        # Keep the control panel exactly as wide as the Canvas.
        self.control_canvas.bind(
            "<Configure>",
            self.update_control_panel_width
        )

        # Create the control sections from top to bottom.
        self.create_upload_section(control_panel)
        self.create_metric_section(control_panel)
        self.create_location_selection_section(control_panel)
        self.create_action_buttons(control_panel)

        # -----------------------------------------------------------
        # RIGHT SIDE: fixed diagram panel
        # -----------------------------------------------------------

        self.chart_panel = ttk.LabelFrame(
            main_frame,
            text="Diagramm",
            style="Card.TLabelFrame",
            padding=16
        )
        self.chart_panel.pack(
            side=tk.RIGHT,
            fill=tk.BOTH,
            expand=True
        )

        # Enable mouse-wheel scrolling anywhere over the control panel.
        self.enable_control_panel_scrolling()

    def update_control_panel_width(self, event=None):
        """
        Keep the control panel as wide as the visible Canvas area.

        Without this, the control panel may become extremely narrow
        because the Canvas item defaults to the widget's requested width.
        """

        # Get the current visible width of the Canvas.
        canvas_width = self.control_canvas.winfo_width()

        # Do nothing before Tkinter has calculated the real window size.
        if canvas_width <= 1:
            return

        # Set the width of only the control-panel window item.
        self.control_canvas.itemconfigure(
            self.control_panel_window_id,
            width=canvas_width
        )
    
    def enable_control_panel_scrolling(self):
        """
        Enable mouse-wheel scrolling anywhere over the control panel.

        The user should not need to hover directly over the scrollbar.
        Linux may use Button-4 and Button-5 instead of MouseWheel,
        depending on the desktop environment and Tk version.
        """

        def scroll_up(event):
            self.control_canvas.yview_scroll(-1, "units")

        def scroll_down(event):
            self.control_canvas.yview_scroll(1, "units")

        def on_mouse_wheel(event):
            # Windows and macOS provide event.delta.
            if event.delta > 0:
                scroll_up(event)
            else:
                scroll_down(event)

        # Bind scrolling to the complete application.
        # This ensures the wheel works when the cursor is above
        # checkboxes, labels, buttons, and other child widgets.
        self.bind_all("<MouseWheel>", on_mouse_wheel)
        self.bind_all("<Button-4>", scroll_up)
        self.bind_all("<Button-5>", scroll_down)

    def create_upload_section(self, parent):
        """Create the Excel upload area."""

        upload_frame = ttk.LabelFrame(
            parent,
            text="Dokument",
            style="Card.TLabelFrame"
        )
        upload_frame.pack(fill=tk.X, pady=(0, 14), ipadx=6, ipady=6)

        self.file_label = ttk.Label(
            upload_frame,
            text="Keine Datei ausgewählt",
            style="Muted.TLabel",
            wraplength=250
        )
        self.file_label.pack(anchor=tk.W, padx=14, pady=(8, 8))

        ttk.Button(
            upload_frame,
            text="Datei hochladen",
            bootstyle="secondary-outline",
            command=self.upload_excel_file
        ).pack(fill=tk.X, padx=14, pady=(0, 12))

    def create_metric_section(self, parent):
        """Create the year and statistic selectors."""

        selection_frame = ttk.LabelFrame(
            parent,
            text="Wähle Jahr und Statistik",
            style="Card.TLabelFrame"
        )
        selection_frame.pack(fill=tk.X, pady=(0, 14), ipadx=6, ipady=6)

        ttk.Label(
            selection_frame,
            text="Jahr"
        ).pack(anchor=tk.W, padx=14, pady=(8, 4))

        self.selected_year = tk.StringVar()

        self.year_dropdown = ttk.Combobox(
            selection_frame,
            textvariable=self.selected_year,
            state="readonly"
        )
        self.year_dropdown.pack(fill=tk.X, padx=14, pady=(0, 12))

        ttk.Label(
            selection_frame,
            text="Statistik"
        ).pack(anchor=tk.W, padx=14, pady=(0, 4))

        self.selected_metric = tk.StringVar()

        self.metric_dropdown = ttk.Combobox(
            selection_frame,
            textvariable=self.selected_metric,
            values=list(AVAILABLE_METRICS.values()),
            state="readonly"
        )
        self.metric_dropdown.pack(fill=tk.X, padx=14, pady=(0, 12))

    def create_location_selection_section(self, parent):
        """
        Create the location and area checkbox lists.

        These checkboxes are part of the scrollable control panel.
        """

        selection_frame = ttk.LabelFrame(
            parent,
            text="Wähle Ortsverein oder Bezirk",
            style="Card.TLabelFrame",
            padding=14
        )
        selection_frame.pack(
            fill=tk.X,
            pady=(0, 14)
        )

        # Shows how many locations and/or areas are selected.
        self.selection_counter = ttk.Label(
            selection_frame,
            text=f"Ausgewählt: 0 / {MAX_SELECTED_ENTRIES}"
        )
        self.selection_counter.pack(
            anchor=tk.W,
            pady=(0, 10)
        )

        # Individual locations.
        ttk.Label(
            selection_frame,
            text="Ortsvereine",
            font=("Segoe UI", 10, "bold")
        ).pack(
            anchor=tk.W,
            pady=(0, 6)
        )

        self.location_checkbox_frame = ttk.Frame(selection_frame)
        self.location_checkbox_frame.pack(
            fill=tk.X
        )

        # Areas of locations.
        ttk.Label(
            selection_frame,
            text="Bezirke",
            font=("Segoe UI", 10, "bold")
        ).pack(
            anchor=tk.W,
            pady=(16, 6)
        )

        self.area_checkbox_frame = ttk.Frame(selection_frame)
        self.area_checkbox_frame.pack(
            fill=tk.X
        )

    def create_action_buttons(self, parent):
        """Create the action buttons."""

        button_frame = ttk.Frame(parent)
        button_frame.pack(fill=tk.X)

        # Primary action: create and display the diagram.
        ttk.Button(
            button_frame,
            text="Zeige Diagramm",
            bootstyle="primary",
            command=self.generate_diagram
        ).pack(fill=tk.X, pady=(0, 10))

        # Creates a line chart showing the selected statistic
        # for the selected locations or areas across all years.
        ttk.Button(
            button_frame,
            text="Verlauf anzeigen",
            bootstyle="secondary-outline",
            command=self.generate_development_diagram
        ).pack(fill=tk.X, pady=(0, 10))

        # Download the currently visible diagram.
        ttk.Button(
            button_frame,
            text="Diagramm runterladen",
            bootstyle="secondary-outline",
            command=self.download_current_diagram
        ).pack(fill=tk.X, pady=(0, 10))

        # Add the current diagram to the PDF queue.
        ttk.Button(
            button_frame,
            text="Diagramm für PDF speichern",
            bootstyle="secondary-outline",
            command=self.add_current_diagram_to_pdf
        ).pack(fill=tk.X, pady=(0, 10))

        # Export all saved diagrams as one multi-page PDF.
        ttk.Button(
            button_frame,
            text="Gespeicherte Diagramme runterladen",
            bootstyle="secondary-outline",
            command=self.download_saved_diagrams_as_pdf
        ).pack(fill=tk.X)

    def upload_excel_file(self):
        """Open a file dialog and load the selected Excel file."""

        file_path = filedialog.askopenfilename(
            title="Wähle eine Datei aus",
            filetypes=[
                ("Excel files", "*.xlsx *.xls"),
                ("All files", "*.*")
            ]
        )

        if not file_path:
            return

        self.excel_file_path = file_path
        self.file_label.config(
            text=os.path.basename(file_path),
            style="TLabel"
        )

        self.load_excel_data(file_path)

    def load_excel_data(self, file_path):
        """
        Read all year sheets and prepare locations, areas, and years.

        The workbook layout is:
        - One sheet per year: 2023, 2024, 2025, 2026
        - Header rows are rows 1 and 2
        - Data begins on row 4
        - 'Zwischensumme' and 'Gesamtsumme' are totals, not locations
        """

        # Read every sheet into a dictionary:
        # {"2023": DataFrame, "2024": DataFrame, ...}
        all_sheets = pd.read_excel(
            file_path,
            sheet_name=None,
            header=None
        )

        # Only process sheets whose names look like years.
        year_sheets = [
            sheet_name
            for sheet_name in all_sheets
            if sheet_name.isdigit()
        ]

        if not year_sheets:
            messagebox.showerror(
                "No year sheets found",
                "The Excel file does not contain sheets named after years."
            )
            return

        # Names that represent totals rather than individual locations.
        excluded_location_names = {
            "Zwischensumme",
            "Gesamtsumme"
        }

        # This list will collect one dictionary for every location and year.
        cleaned_rows = []

        # Process every year sheet.
        for sheet_name in year_sheets:

            # THIS LINE WAS MISSING.
            # It gets the DataFrame for the current year sheet.
            sheet = all_sheets[sheet_name]

            # The first three Excel rows contain headers.
            # Excel row 4 is DataFrame index 3.
            # Therefore, start reading from index 3.
            data_rows = sheet.iloc[3:]
            # Go through every row in the current year sheet.
            for _, row in sheet.iterrows():

                area = row.iloc[1]
                location = row.iloc[2]

                # Skip empty rows and rows without an area or location name.
                if not isinstance(area, str) or not isinstance(location, str):
                    continue

                # Remove extra spaces and line breaks from names.
                area = area.strip()
                location = location.strip()

                # A valid area must look like 'Bezirk 1', 'Bezirk 2', etc.
                # This prevents header text such as 'Bezirk' from becoming an area.
                if not area.startswith("Bezirk "):
                    continue

                area_number_text = area.replace("Bezirk ", "").strip()

                # The text after 'Bezirk ' must be a number.
                if not area_number_text.isdigit():
                    continue

                # Normalize the area name, for example:
                # 'Bezirk 1 ' becomes 'Bezirk 1'
                area = f"Bezirk {int(area_number_text)}"

                # Skip subtotal and grand-total rows.
                # They are not individual locations.
                if location in excluded_location_names:
                    continue

                # Convert the normal statistics to numbers.
                # Missing or invalid values become 0.
                total_hikes = self.convert_to_number_or_zero(row.iloc[3])
                total_participants = self.convert_to_number_or_zero(row.iloc[5])
                hiking_leaders = self.convert_to_number_or_zero(row.iloc[21])
                certified_hiking_leaders = self.convert_to_number_or_zero(row.iloc[22])

                # Distance is special:
                # A zero in 'W.km' means that no distance data was recorded.
                # Keep it as NaN so the diagram can display 'No data'.
                total_km = pd.to_numeric(row.iloc[4], errors="coerce")

                if pd.isna(total_km) or total_km == 0:
                    total_km = float("nan")

                cleaned_rows.append({
                    "year": int(sheet_name),
                    "area": area,
                    "location": location,
                    "total_hikes": total_hikes,
                    "total_km": total_km,
                    "total_participants": total_participants,
                    "hiking_leaders": hiking_leaders,
                    "certified_hiking_leaders": certified_hiking_leaders,
                })

        # Convert the collected rows into a DataFrame.
        self.data = pd.DataFrame(cleaned_rows)

        # Store all years in chronological order.
        self.available_years = sorted(
            self.data["year"].unique().tolist()
        )

        # Store every individual location found in any year.
        self.available_locations = sorted(
            self.data["location"].unique().tolist()
        )

        # Build a mapping from each area to its member locations.
        self.area_members = {}

        for area, group in self.data.groupby("area"):
            self.area_members[area] = sorted(
                group["location"].unique().tolist()
            )

        # Sort areas numerically:
        # Bezirk 1, Bezirk 2, ..., Bezirk 10
        # Normal alphabetical sorting would place Bezirk 10 before Bezirk 2.
        self.available_areas = sorted(
            self.area_members.keys(),
            key=self.get_area_sort_key
        )

        # Fill the year dropdown.
        self.year_dropdown["values"] = [
            str(year) for year in self.available_years
        ]

        # Select the earliest year by default.
        if self.available_years:
            self.selected_year.set(str(self.available_years[0]))

        # Create the location and area checkboxes.
        self.create_location_checkboxes(self.available_locations)
        self.create_area_checkboxes(self.available_areas)
        self.update_selection_counter()
    def create_location_checkboxes(self, locations):
        """
        Create one checkbox for every individual location.

        Each checkbox receives its own BooleanVar so the application can
        later determine exactly which locations were selected.
        """

        # Remove checkboxes from a previously loaded Excel file.
        for widget in self.location_checkbox_frame.winfo_children():
            widget.destroy()

        self.location_variables.clear()

        for location in locations:
            variable = tk.BooleanVar(value=False)

            # Whenever the checkbox changes, enforce the maximum selection limit.
            variable.trace_add(
                "write",
                lambda *_: self.enforce_selection_limit()
            )

            checkbutton = ttk.Checkbutton(
                self.location_checkbox_frame,
                text=location,
                variable=variable,
                command=self.update_selection_counter
            )
            checkbutton.pack(anchor=tk.W, pady=2)

            self.location_variables[location] = variable

    def create_area_checkboxes(self, areas):
        """
        Create one checkbox for every predefined area.

        Selecting an area means: show the summed total of all locations
        belonging to that area.
        """

        for widget in self.area_checkbox_frame.winfo_children():
            widget.destroy()

        self.area_variables.clear()

        for area in areas:
            variable = tk.BooleanVar(value=False)

            variable.trace_add(
                "write",
                lambda *_: self.enforce_selection_limit()
            )

            checkbutton = ttk.Checkbutton(
                self.area_checkbox_frame,
                text=area,
                variable=variable,
                command=self.update_selection_counter
            )
            checkbutton.pack(anchor=tk.W, pady=2)

            self.area_variables[area] = variable

    def get_selected_locations(self):
        """Return a list of the individual locations currently selected."""

        return [
            location
            for location, variable in self.location_variables.items()
            if variable.get()
        ]

    def get_selected_areas(self):
        """Return a list of the areas currently selected."""

        return [
            area
            for area, variable in self.area_variables.items()
            if variable.get()
        ]

    def update_selection_counter(self):
        """Update the label showing how many entries are selected."""

        selected_count = (
            len(self.get_selected_locations()) +
            len(self.get_selected_areas())
        )

        self.selection_counter.config(
            text=f"Ausgewählt: {selected_count} / {MAX_SELECTED_ENTRIES}"
        )

    def enforce_selection_limit(self):
        """
        Prevent the user from selecting more than MAX_SELECTED_ENTRIES items.

        This is needed because a chart with too many bars becomes difficult
        to read and may not fit nicely on the screen.
        """

        if self.updating_selection:
            return

        selected_locations = self.get_selected_locations()
        selected_areas = self.get_selected_areas()
        total_selected = len(selected_locations) + len(selected_areas)

        if total_selected <= MAX_SELECTED_ENTRIES:
            self.update_selection_counter()
            return

        self.updating_selection = True

        # Find the checkbox that was most recently changed and uncheck it.
        # A simple approach is to uncheck the last selected location or area.
        if selected_areas and self.area_variables[selected_areas[-1]].get():
            self.area_variables[selected_areas[-1]].set(False)
        elif selected_locations:
            self.location_variables[selected_locations[-1]].set(False)

        self.updating_selection = False
        self.update_selection_counter()

        messagebox.showinfo(
            "Auswahlgrenze erreicht.",
            f"Es können maximal {MAX_SELECTED_ENTRIES} Ortsvereine oder Bezirke gewählt werden."
        )   

    def convert_to_number_or_zero(self, value):
        """
        Convert an Excel cell to a number.

        If the cell is empty, invalid, or cannot be converted,
        return 0 instead.

        This is used for statistics where zero is a valid value,
        such as number of hikes, participants, and hiking leaders.
        """

        number = pd.to_numeric(value, errors="coerce")

        # If the Excel cell was empty or invalid, use 0.
        if pd.isna(number):
            return 0

        return number

    def get_area_sort_key(self, area_name):
        """
        Return a numeric sorting key for an area name.

        This ensures the areas appear in this order:
        Bezirk 1, Bezirk 2, ..., Bezirk 10

        Normal alphabetical sorting would place 'Bezirk 10'
        before 'Bezirk 2' because it compares the first character,
        '1', before '2'.
        """

        # Remove 'Bezirk ' and convert the remaining text to a number.
        area_number_text = area_name.replace("Bezirk ", "").strip()

        # If the name is unexpected, place it at the end.
        if not area_number_text.isdigit():
            return 999999

        return int(area_number_text)

    def get_metric_column_name(self):
        """
        Convert the English label selected in the dropdown into the
        internal DataFrame column name.

        For example:
        'Total number of km' becomes 'total_km'
        """

        selected_label = self.selected_metric.get()

        for internal_column_name, display_label in AVAILABLE_METRICS.items():
            if display_label == selected_label:
                return internal_column_name

        return None
    def generate_diagram(self):
        """
        Create a bar chart for the selected year, statistic, and entries.
        """

        if self.data is None:
            messagebox.showwarning(
                "Keine Daten geladen.",
                "Lade zuerste eine Datei hoch."
            )
            return

        metric_column = self.get_metric_column_name()

        if metric_column is None:
            messagebox.showwarning(
                "Keine Statistik ausgewählt.",
                "Wähle eine Statistik zum anzeigen aus."
            )
            return

        year = self.selected_year.get()

        if not year:
            messagebox.showwarning(
                "Kein Jahr ausgewählt.",
                "Wähle ein Jahr aus."
            )
            return

        year = int(year)

        selected_locations = self.get_selected_locations()
        selected_areas = self.get_selected_areas()

        if not selected_locations and not selected_areas:
            messagebox.showwarning(
                "Keine Vereine ausgewählt",
                "Wähle mindestens einen Ortsverein oder Bezirk aus."
            )
            return

        labels = []
        values = []

        # Add one bar for every selected individual location.
        for location in selected_locations:
            matching_rows = self.data[
                (self.data["year"] == year) &
                (self.data["location"] == location)
            ]

            # If the location did not exist in this year, use 0.
            # If it existed but its km value was not recorded, keep NaN.
            if matching_rows.empty:
                value = 0
            else:
                value = matching_rows[metric_column].sum(min_count=1)

            labels.append(location)
            values.append(value)

        # Add one bar for every selected area.
        for area in selected_areas:
            member_locations = self.area_members.get(area, [])

            area_rows = self.data[
                (self.data["year"] == year) &
                (self.data["location"].isin(member_locations))
            ]

            # min_count=1 means: if every value is NaN, the result is NaN.
            # This prevents an area with no recorded km data from being
            # incorrectly displayed as 0 km.
            area_value = area_rows[metric_column].sum(min_count=1)

            labels.append(f"{area} (gesamt)")
            values.append(area_value)

        self.display_bar_chart(labels, values, metric_column)

    def generate_development_diagram(self):
        """
        Create a line chart showing one or more locations or areas
        across all available years.

        The user selects:
        - One statistic
        - One or more locations and/or areas

        The year dropdown is intentionally ignored because this diagram
        always shows every available year.
        """

        if self.data is None:
            messagebox.showwarning(
                "Keine Daten geladen",
                "Lade eine Datei hoch."
            )
            return

        metric_column = self.get_metric_column_name()

        if metric_column is None:
            messagebox.showwarning(
                "Keine Statistik ausgewählt.",
                "Wähle eine Statistik aus."
            )
            return

        selected_locations = self.get_selected_locations()
        selected_areas = self.get_selected_areas()

        if not selected_locations and not selected_areas:
            messagebox.showwarning(
                "Keine Vereine ausgewählt.",
                "Wähle mindestens einen Ortsverein oder Bezirk."
            )
            return

        # Use every year that exists in the cleaned data.
        years = self.available_years

        labels = []
        series = {}

        # Create one line for every selected individual location.
        for location in selected_locations:
            values = []

            for year in years:
                matching_rows = self.data[
                    (self.data["year"] == year) &
                    (self.data["location"] == location)
                ]

                if matching_rows.empty:
                    # The location did not exist in this year.
                    value = 0
                else:
                    # If every value is NaN, keep NaN so the chart
                    # can display 'No data'.
                    value = matching_rows[metric_column].sum(min_count=1)

                values.append(value)

            labels.append(location)
            series[location] = values

        # Create one line for every selected area.
        for area in selected_areas:
            member_locations = self.area_members.get(area, [])
            values = []

            for year in years:
                area_rows = self.data[
                    (self.data["year"] == year) &
                    (self.data["location"].isin(member_locations))
                ]

                # If no member location has a recorded value,
                # keep NaN so the chart displays 'No data'.
                value = area_rows[metric_column].sum(min_count=1)

                values.append(value)

            area_name = f"{area} (gesamt)"
            labels.append(area_name)
            series[area_name] = values

        self.display_line_chart(
            years=years,
            series=series,
            metric_column=metric_column
        )    

    def display_bar_chart(self, labels, values, metric_column):
        """
        Display a modern, clean bar chart.

        Missing values are shown as 'No data' rather than zero.
        """

        self.clear_chart_area()

        figure = Figure(figsize=(8, 5), dpi=100)
        figure.set_facecolor("#FFFFFF")

        axis = figure.add_subplot(111)
        axis.set_facecolor("#FFFFFF")

        # Muted green bars with a subtle darker edge.
        axis.bar(
            labels,
            values,
            color="#2F6B4F",
            edgecolor="#265941",
            linewidth=0.8,
            width=0.62
        )

        # Clear, restrained titles and labels.
        axis.set_title(
            AVAILABLE_METRICS[metric_column],
            fontsize=13,
            fontweight="bold",
            color="#212925",
            pad=16
        )

        axis.set_xlabel(
            "Ortsverein/Bezirk",
            fontsize=10,
            color="#212925",
            labelpad=10
        )

        axis.set_ylabel(
            AVAILABLE_METRICS[metric_column],
            fontsize=10,
            color="#212925",
            labelpad=10
        )

        # Larger, readable tick labels.
        axis.tick_params(
            axis="both",
            labelsize=9,
            colors="#212925",
            length=0
        )

        # Light horizontal gridlines only.
        axis.grid(
            axis="y",
            color="#E4E8E4",
            linewidth=0.9
        )

        axis.set_axisbelow(True)

        # Remove unnecessary chart borders.
        for side in ["top", "right"]:
            axis.spines[side].set_visible(False)

        for side in ["left", "bottom"]:
            axis.spines[side].set_color("#DCE1DC")

        # Rotate location names if needed.
        figure.autofmt_xdate(rotation=30)

        # Mark missing values clearly.
        for index, value in enumerate(values):
            if pd.isna(value):
                axis.text(
                    index,
                    0,
                    "Keine Daten",
                    ha="center",
                    va="bottom",
                    rotation=90,
                    fontsize=8,
                    color="#6B756F"
                )

        figure.tight_layout()

        canvas = FigureCanvasTkAgg(figure, master=self.chart_panel)
        canvas.draw()
        canvas.get_tk_widget().pack(
            fill=tk.BOTH,
            expand=True,
            padx=14,
            pady=14
        )

        self.current_figure = figure
        self.current_canvas = canvas

    def display_line_chart(self, years, series, metric_column):
        """
        Display a line chart showing the development of one or more
        locations or areas across several years.

        Parameters:
        - years: list of years, for example [2023, 2024, 2025]
        - series: dictionary mapping a location or area name to a list of values
        - metric_column: internal column name of the selected statistic
        """

        self.clear_chart_area()

        # Create a white Matplotlib figure.
        figure = Figure(figsize=(8, 5), dpi=100)
        figure.set_facecolor("#FFFFFF")

        axis = figure.add_subplot(111)
        axis.set_facecolor("#FFFFFF")

        # Convert years to strings so Matplotlib treats them as categories.
        year_labels = [str(year) for year in years]

        # Draw one line for every selected location or area.
        for name, values in series.items():
            axis.plot(
                year_labels,
                values,
                marker="o",
                linewidth=2,
                markersize=5,
                label=name
            )

        # Chart title and axis labels.
        axis.set_title(
            f"{AVAILABLE_METRICS[metric_column]} über die Jahre",
            fontsize=13,
            fontweight="bold",
            color="#212925",
            pad=16
        )

        axis.set_xlabel(
            "Jahr",
            fontsize=10,
            color="#212925",
            labelpad=10
        )

        axis.set_ylabel(
            AVAILABLE_METRICS[metric_column],
            fontsize=10,
            color="#212925",
            labelpad=10
        )

        # Make the axis text readable.
        axis.tick_params(
            axis="both",
            labelsize=9,
            colors="#212925",
            length=0
        )

        # Add a subtle horizontal grid.
        axis.grid(
            axis="y",
            color="#E4E8E4",
            linewidth=0.9
        )

        axis.set_axisbelow(True)

        # Remove unnecessary borders.
        axis.spines["top"].set_visible(False)
        axis.spines["right"].set_visible(False)
        axis.spines["left"].set_color("#DCE1DC")
        axis.spines["bottom"].set_color("#DCE1DC")

        # Show the legend only when more than one line is displayed.
        if len(series) > 1:
            axis.legend(
                fontsize=9,
                frameon=False
            )

        figure.tight_layout()

        # Embed the chart in the Tkinter interface.
        canvas = FigureCanvasTkAgg(figure, master=self.chart_panel)
        canvas.draw()
        canvas.get_tk_widget().pack(
            fill=tk.BOTH,
            expand=True,
            padx=14,
            pady=14
        )

        self.current_figure = figure
        self.current_canvas = canvas

    def clear_chart_area(self):
        """Remove the currently displayed chart before creating a new one."""

        if self.current_canvas is not None:
            self.current_canvas.get_tk_widget().destroy()
            self.current_canvas = None
            self.current_figure = None

    def download_current_diagram(self):
        """
        Save the currently displayed diagram to the user's computer.

        The user can choose PNG, PDF, or SVG in the save dialog.
        """

        # A diagram must exist before it can be downloaded.
        if self.current_figure is None:
            messagebox.showwarning(
                "Kein Diagramm",
                "Generiere ein Diagramm bevor du runterlädst."
            )
            return

        # Ask the user where to save the file.
        file_path = filedialog.asksaveasfilename(
            title="Speicher Diagramm",
            defaultextension=".png",
            filetypes=[
                ("PNG image", "*.png"),
                ("PDF file", "*.pdf"),
                ("SVG image", "*.svg")
            ]
        )

        # If the user cancels the save dialog, do nothing.
        if not file_path:
            return

        # Export the currently displayed Matplotlib figure.
        self.current_figure.savefig(file_path, bbox_inches="tight")

        messagebox.showinfo(
            "Diagramm heruntergeladen.",
            "Diagramm erfolgreich gespeichert."
        )

    def add_current_diagram_to_pdf(self):
        """Add the currently displayed diagram and its settings to the PDF queue."""

        if self.current_figure is None:
            messagebox.showwarning(
                "Kein Diagramm",
                "Generiere ein Diagramm, bevor du es speicherst."
            )
            return

        self.saved_diagrams.append({
            "figure": self.current_figure,
            "year": self.selected_year.get(),
            "metric": self.selected_metric.get(),
            "locations": self.get_selected_locations(),
            "areas": self.get_selected_areas()
        })

        messagebox.showinfo(
            "Diagramm gespeichert",
            f"{len(self.saved_diagrams)} Diagramm(e) sind bereit zum runterladen."
        )


    def download_saved_diagrams_as_pdf(self):
        """Export all saved diagrams as pages in one PDF file."""

        if not self.saved_diagrams:
            messagebox.showwarning(
                "Keine gespeicherten Diagramme",
                "Speicher mindestens 1 Diagramm bevor du herunterlädst.."
            )
            return

        file_path = filedialog.asksaveasfilename(
            title="Speicher Diagramme als PDF",
            defaultextension=".pdf",
            filetypes=[("PDF file", "*.pdf")]
        )

        if not file_path:
            return

        with PdfPages(file_path) as pdf:
            for saved_diagram in self.saved_diagrams:
                pdf.savefig(
                    saved_diagram["figure"],
                    bbox_inches="tight"
                )

        messagebox.showinfo(
            "PDF erstellt",
            f"{len(self.saved_diagrams)} Diagramm(e) als PDF exportiert."
        )

    def open_multiple_download_form(self):
        """
        Open a window where the user can choose several diagrams to export.

        Placeholder function.

        Possible approach:
        - Let the user select several metrics.
        - Let the user select one shared set of locations/areas.
        - Export one image per selected metric.
        """

        download_window = tk.Toplevel(self)
        download_window.title("Mehrere Diagramme runterladen")
        download_window.geometry("500x500")
        download_window.transient(self)
        download_window.grab_set()

        ttk.Label(
            download_window,
            text="Wähle die Statistiken, die du runterladen möchtest:",
            wraplength=420
        ).pack(padx=15, pady=15)

        self.selected_download_metrics = {}

        for metric_label in AVAILABLE_METRICS.values():
            variable = tk.BooleanVar(value=False)

            ttk.Checkbutton(
                download_window,
                text=metric_label,
                variable=variable
            ).pack(anchor=tk.W, padx=25, pady=3)

            self.selected_download_metrics[metric_label] = variable

        ttk.Button(
            download_window,
            text="Lade ausgewählte Diagramme runter.",
            command=self.download_selected_diagrams
        ).pack(pady=20)

    def download_selected_diagrams(self):
        """
        Export one diagram for every metric selected in the download form.

        Placeholder function.

        Expected responsibilities:
        1. Determine which metrics were selected.
        2. Ask for an output folder.
        3. Use the currently selected locations and areas.
        4. Generate and save one chart per selected metric.
        """

        selected_metrics = [
            metric_label
            for metric_label, variable in self.selected_download_metrics.items()
            if variable.get()
        ]

        if not selected_metrics:
            messagebox.showwarning(
                "Keine Diagramme ausgewählt.",
                "Wähle mindestens eine Statistik."
            )
            return

        output_folder = filedialog.askdirectory(
            title="Wähle den Ordner für die Diagramme"
        )

        if not output_folder:
            return

        # TODO:
        # For each selected metric:
        # 1. Calculate values for the selected locations/areas.
        # 2. Create a Matplotlib figure.
        # 3. Save it using a clear filename.
        #
        # Example:
        # for metric_label in selected_metrics:
        #     metric_column = ...
        #     figure = self.create_bar_chart_figure(labels, values, metric_column)
        #     safe_name = metric_label.replace(" ", "_").lower()
        #     file_path = os.path.join(output_folder, safe_name + ".png")
        #     figure.savefig(file_path, bbox_inches="tight")

        pass


if __name__ == "__main__":
    app = HikingClubDashboard()
    app.mainloop()
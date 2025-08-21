import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from tkinter import messagebox
import matplotlib.pyplot as plt
import matplotlib.patches as patches
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg, NavigationToolbar2Tk
import os
from utils.range_optimizer import parse_cell_address, format_range # Assuming these are in the optimizer

class ChartVisualizer:
    def __init__(self, parent, pane, formulas_to_summarize, selected_links):
        self.parent = parent
        self.pane = pane
        self.formulas_to_summarize = formulas_to_summarize
        # selected_links: list[str]
        self.selected_links = selected_links
        # Build mapping: link -> set(addresses)
        self.link_to_addresses = self._collect_affected_addresses()
        # Build combo mapping: frozenset(link_index) -> list(addresses)
        self.combo_to_addresses = self._build_combinations()

        if not any(self.combo_to_addresses.values()):
            msg = "No cells found that are affected by the selected external link(s)."
            if self.selected_links:
                msg += "\n\nSelected:\n- " + "\n- ".join(self.selected_links)
            messagebox.showinfo("No Affected Cells", msg, parent=self.parent)
            return

        self.create_chart_window()

    def _collect_affected_addresses(self):
        link_map = {link: set() for link in self.selected_links}
        try:
            address_idx = self.pane.view.tree_columns.index("address")
            formula_idx = self.pane.view.tree_columns.index("formula")
        except ValueError:
            address_idx, formula_idx = 1, 2 # Fallback

        for formula_data in self.formulas_to_summarize:
            if len(formula_data) > formula_idx and len(formula_data) > address_idx:
                formula_text = str(formula_data[formula_idx])
                addr = formula_data[address_idx]
                for link in self.selected_links:
                    if link in formula_text:
                        link_map[link].add(addr)
        return link_map

    def _build_combinations(self):
        # assign each selected link an index for compact combination keys
        link_index = {link: i for i, link in enumerate(self.selected_links)}
        # Determine all addresses that appear in any selected link
        all_addresses = set()
        for s in self.link_to_addresses.values():
            all_addresses.update(s)
        combo_map = {}
        for addr in all_addresses:
            combo = frozenset(i for link, i in link_index.items() if addr in self.link_to_addresses.get(link, set()))
            combo_map.setdefault(combo, []).append(addr)
        return combo_map

    def create_chart_window(self):
        self.chart_window = tk.Toplevel(self.parent)
        self.chart_window.title("Visual Chart - Affected Ranges")
        self.chart_window.geometry("1000x700")
        # Ensure standard window controls (minimize/maximize/close) are available
        try:
            self.chart_window.attributes("-toolwindow", False)
        except Exception:
            pass
        self.chart_window.resizable(True, True)

        control_frame = ttk.Frame(self.chart_window)
        control_frame.pack(fill=tk.X, padx=10, pady=5)
        ttk.Label(control_frame, text="View Mode: Full Used Range").pack(side=tk.LEFT, padx=(0, 5))

        summary_frame = ttk.LabelFrame(self.chart_window, text="Summary Information", padding=10)
        summary_frame.pack(fill=tk.X, padx=10, pady=(0, 5))
        self.summary_labels = {
            'worksheet': ttk.Label(summary_frame, text="Current File: "),
            'external_link': ttk.Label(summary_frame, text="Selected External Link(s): ", wraplength=1000)
        }
        self.summary_labels['worksheet'].grid(row=0, column=0, columnspan=2, sticky=tk.W, pady=(0, 5))
        self.summary_labels['external_link'].grid(row=1, column=0, columnspan=2, sticky=tk.W)

        self.chart_frame = ttk.Frame(self.chart_window)
        self.chart_frame.pack(fill=tk.BOTH, expand=True)

        self.create_chart()

        # Add bottom button frame
        bottom_button_frame = ttk.Frame(self.chart_window)
        bottom_button_frame.pack(fill=tk.X, padx=10, pady=5)
        
        export_button = ttk.Button(bottom_button_frame, text="Export Chart", command=self.export_chart)
        export_button.pack(side=tk.RIGHT, padx=(0, 5))
        
        close_button = ttk.Button(bottom_button_frame, text="Close", command=self.chart_window.destroy)
        close_button.pack(side=tk.RIGHT)

    def create_chart(self):
        for widget in self.chart_frame.winfo_children():
            widget.destroy()

        # Build legend entries and rectangles per combination
        # Assign colors for up to 6 basic combinations (1..N and overlaps)
        base_colors = [
            (0.9, 0.4, 0.4, 0.9),  # red-ish
            (0.4, 0.6, 0.9, 0.9),  # blue-ish
            (0.5, 0.8, 0.4, 0.9),  # green-ish
            (0.9, 0.7, 0.3, 0.9),  # orange-ish
            (0.7, 0.5, 0.9, 0.9),  # purple-ish
            (0.4, 0.8, 0.8, 0.9),  # teal-ish
        ]

        # Convert addresses to coords per combination
        parsed_combos = {}
        for combo, addrs in self.combo_to_addresses.items():
            coords = []
            for addr in addrs:
                c = parse_cell_address(addr)
                if c:
                    coords.append(c)
            if coords:
                parsed_combos[combo] = coords

        if not parsed_combos:
            messagebox.showerror("Error", "Could not parse cell addresses for visualization.", parent=self.chart_window)
            return

        # Determine drawing/legend order: single links first (by index), then multi-link combos (by size, then index)
        combos_sorted = sorted(parsed_combos.keys(), key=lambda k: (len(k), list(sorted(k))))
        # Build color + hatch map per combo
        hatches = ['/', '\\', '|', '-', '+', 'x', 'o', 'O', '.', '*']
        combo_color_map = {}
        combo_hatch_map = {}
        for idx, combo in enumerate(combos_sorted):
            combo_color_map[combo] = base_colors[idx % len(base_colors)]
            combo_hatch_map[combo] = hatches[idx % len(hatches)]

        try:
            used_range = self.pane.worksheet.UsedRange
            display_min_row, display_max_row = used_range.Row, used_range.Row + used_range.Rows.Count - 1
            display_min_col, display_max_col = used_range.Column, used_range.Column + used_range.Columns.Count - 1
            view_title = "Worksheet Overview - Full Used Range"
        except Exception:
            display_min_col, display_max_col = 1, 10
            display_min_row, display_max_row = 1, 20
            view_title = "Worksheet Overview - Default Range"

        # Compute total unique affected cell count across all combinations
        unique_coords = set()
        for coords in parsed_combos.values():
            for col, row in coords:
                unique_coords.add((col, row))
        total_affected = len(unique_coords)
        self.total_affected = total_affected

        # Make hatch lines thicker for better visibility
        plt.rcParams['hatch.linewidth'] = 2.0
        fig, ax = plt.subplots(figsize=(12, 8))
        fig.patch.set_facecolor('white')
        # Increase bottom margin to host a vertical legend below
        plt.subplots_adjust(top=0.80, bottom=0.30, left=0.08, right=0.95)

        col_range = display_max_col - display_min_col + 1
        row_range = display_max_row - display_min_row + 1

        # Grid background
        col_step = max(1, col_range // 20) if col_range > 50 else 1
        row_step = max(1, row_range // 20) if row_range > 50 else 1
        ax.set_xticks([i - 0.5 for i in range(display_min_col, display_max_col + 2, col_step)], minor=True)
        ax.set_yticks([i - 0.5 for i in range(display_min_row, display_max_row + 2, row_step)], minor=True)
        ax.grid(which='minor', color='lightgray', linestyle='-', linewidth=0.5)

        # Used range background
        used_rect = patches.Rectangle((display_min_col - 0.5, display_min_row - 0.5), col_range, row_range, linewidth=2, edgecolor='blue', facecolor='lightblue', alpha=0.1)
        ax.add_patch(used_rect)

        # Highlight affected cells per combination
        # combo is a frozenset of link indexes; derive a color index by hashing
        for combo in combos_sorted:
            coords = parsed_combos[combo]
            if not coords:
                continue
            face_r, face_g, face_b, face_a = combo_color_map[combo]
            alpha = max(0.4, min(0.9, face_a - 0.1 * (len(combo)-1)))
            hatch = combo_hatch_map.get(combo, None)
            for col, row in coords:
                # Use darker hatch by drawing an outline box to increase contrast
                rect = patches.Rectangle((col - 0.5, row - 0.5), 1, 1, linewidth=1.5,
                                         edgecolor=(face_r*0.6, face_g*0.6, face_b*0.6, 1.0), facecolor=(face_r, face_g, face_b, alpha), hatch=hatch)
                ax.add_patch(rect)

        ax.set_xlim(display_min_col - 0.5, display_max_col + 0.5)
        ax.set_ylim(display_max_row + 0.5, display_min_row - 0.5) # Inverted Y-axis

        # Labels
        def col_num_to_letter(n):
            string = ""
            while n > 0:
                n, remainder = divmod(n - 1, 26)
                string = chr(65 + remainder) + string
            return string

        col_ticks = list(range(display_min_col, display_max_col + 1, col_step))
        ax.set_xticks(col_ticks)
        ax.set_xticklabels([col_num_to_letter(c) for c in col_ticks])
        ax.xaxis.set_label_position('top')
        ax.xaxis.tick_top()

        row_ticks = list(range(display_min_row, display_max_row + 1, row_step))
        ax.set_yticks(row_ticks)
        ax.set_yticklabels(row_ticks)

        title_links = ", ".join([f"Link {i+1}" for i in range(len(self.selected_links))])
        ax.set_title(f'{view_title}\n{total_affected} cells affected by selected external link(s): {title_links}', fontsize=12, fontweight='bold', pad=30)
        ax.set_xlabel('Columns', fontsize=10)
        ax.set_ylabel('Rows', fontsize=10)

        # Build precise legend: Single links and every actual overlap combination
        legend_elements = [patches.Patch(facecolor='lightblue', edgecolor='blue', alpha=0.3, label='Used Range')]
        # Single-link legends (combos of size 1)
        for combo in combos_sorted:
            if len(combo) == 1:
                face_r, face_g, face_b, face_a = combo_color_map[combo]
                label = ", ".join([f"Link {i+1}" for i in combo])
                legend_elements.append(patches.Patch(facecolor=(face_r, face_g, face_b, 0.8), edgecolor=(face_r, face_g, face_b, 1.0), label=label, hatch=combo_hatch_map.get(combo)))
        # Overlap combinations (size >= 2)
        seen_labels = set()
        for combo in combos_sorted:
            if len(combo) >= 2:
                face_r, face_g, face_b, face_a = combo_color_map[combo]
                label = "+".join([f"Link {i+1}" for i in combo])
                if label not in seen_labels:
                    seen_labels.add(label)
                    legend_elements.append(patches.Patch(facecolor=(face_r, face_g, face_b, 0.6), edgecolor=(face_r, face_g, face_b, 1.0), label=label, hatch=combo_hatch_map.get(combo)))
        # Place legend at bottom, vertical list with multiple columns if needed
        ax.legend(handles=legend_elements, loc='upper center', bbox_to_anchor=(0.5, -0.20), borderaxespad=0., ncol=2, frameon=True)

        self.update_summary_labels()

        canvas = FigureCanvasTkAgg(fig, master=self.chart_frame)
        canvas.draw()
        canvas.get_tk_widget().pack(fill=tk.BOTH, expand=True)

        # Built-in Matplotlib toolbar (pan/zoom/save) pinned to the top-right inside the chart window
        toolbar_frame = ttk.Frame(self.chart_window)
        toolbar_frame.place(relx=1.0, rely=0.0, anchor='ne')
        self.toolbar = NavigationToolbar2Tk(canvas, toolbar_frame)
        self.toolbar.update()
        self.fig = fig

    def update_summary_labels(self):
        try:
            workbook_path = self.pane.workbook.FullName
            workbook_name = os.path.basename(workbook_path)
            worksheet_name = self.pane.worksheet.Name
            full_path_info = f"{os.path.dirname(workbook_path)}\n[{workbook_name}]{worksheet_name}"
        except Exception:
            full_path_info = "Unknown Workbook/Worksheet"
        
        self.summary_labels['worksheet'].config(text=f"Current File: {full_path_info}")
        # Compose selected links summary with explicit numbering (Link 1, Link 2, ...)
        if len(self.selected_links) == 1:
            links_text = f"Link 1: {self.selected_links[0]}"
        else:
            lines = []
            for i, link in enumerate(self.selected_links, 1):
                lines.append(f"Link {i}: {link}")
            links_text = "\n".join(lines)
        # The chart title already shows total affected cells; omit here to reduce clutter
        self.summary_labels['external_link'].config(text=f"Selected External Link(s):\n{links_text}")

    def export_chart(self):
        file_path = filedialog.asksaveasfilename(
            title="Save Chart",
            defaultextension=".png",
            filetypes=[("PNG files", "*.png"), ("PDF files", "*.pdf"), ("SVG files", "*.svg")],
            parent=self.chart_window
        )
        if file_path and hasattr(self, 'fig'):
            try:
                self.fig.savefig(file_path, dpi=300, bbox_inches='tight')
                messagebox.showinfo("Export Complete", f"Chart saved to:\n{file_path}", parent=self.chart_window)
            except Exception as e:
                messagebox.showerror("Export Error", f"Failed to save chart:\n{str(e)}", parent=self.chart_window)

def show_visual_chart(summary_window, summary_tree, pane, formulas_to_summarize):
    """
    Show the visual chart for one or more selected external links.
    Supports multi-select in the External Links TreeView.
    """
    selected_items = summary_tree.selection()
    if not selected_items:
        messagebox.showwarning("No Selection", "Please select one or more external link(s) from the list first.", parent=summary_window)
        return

    selected_links = []
    for item in selected_items:
        vals = summary_tree.item(item, "values")
        if vals and len(vals) >= 1:
            selected_links.append(vals[0])

    # Guard: limit to at most 5 links for readability
    if len(selected_links) > 5:
        messagebox.showinfo("Too Many Selections", "Please select at most 5 external links for visualization.", parent=summary_window)
        return

    # A) Clear Old Link display in SummaryWindow when multi-select
    if len(selected_links) > 1:
        try:
            if hasattr(summary_window, 'old_link_var'):
                summary_window.old_link_var.set("<No selection>")
            if hasattr(summary_window, '_set_old_link_display'):
                summary_window._set_old_link_display("<No selection>")
        except Exception:
            pass

    ChartVisualizer(summary_window, pane, formulas_to_summarize, selected_links)

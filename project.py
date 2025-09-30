import sys
import os
import pandas as pd
from PySide6.QtWidgets import QApplication, QMainWindow, QLabel, QComboBox, QDateEdit, QPushButton, QTableWidget, QTableWidgetItem, QVBoxLayout, QWidget, QHeaderView, QMessageBox
from PySide6.QtCore import QDate, QPoint
from PySide6.QtGui import QPixmap, QImage, QPainter
file_path = 'GUI PROJECT.xlsx'  # Use the correct path based on your file location


def main():
    app = QApplication(sys.argv)
    try:
        raw_data, date_columns = load_data(file_path)
    except FileNotFoundError as e:
        QMessageBox.critical(None, "File Error", str(e))
        sys.exit(1)
    window = FloorDataFilter(raw_data, date_columns)
    window.render_offscreen_and_save()
    sys.exit(app.exec())


def load_data(file_path):
    if not os.path.exists(file_path):
        raise FileNotFoundError(f"File not found: {file_path}")

    # Adjusted based on inspection
    raw_data = pd.read_excel(file_path, sheet_name='raw_data', header=2)
    raw_data.columns = raw_data.columns.str.strip()
    date_columns = ['Ground WP Floor Date', 'First Floor Date', 'First WP Floor Date',
                    'Roof Floor Date', 'Parapet WP Floor Date']
    for col in date_columns:
        raw_data[col] = pd.to_datetime(raw_data[col], errors='coerce')
    return raw_data, date_columns


def filter_data(raw_data, floor_type, cluster, zone, start_date, end_date):
    headers, filter_col, date_col = get_headers_and_filters(floor_type)
    if headers:
        filtered_data = raw_data[(raw_data[filter_col].isin([1, 100])) &
                                 (raw_data[date_col] >= pd.to_datetime(start_date)) &
                                 (raw_data[date_col] <= pd.to_datetime(end_date))]

        if cluster != "All Clusters":
            filtered_data = filtered_data[filtered_data['Cluster'] == cluster]
        if zone != "All Zones":
            filtered_data = filtered_data[filtered_data['Zone'] == zone]
    return filtered_data, headers


def get_headers_and_filters(floor_type):
    if floor_type == "Ground Floor Wall Panel":
        headers = ['villa', 'Zone', 'Cluster',
                   'Ground WP Floor %', 'Ground WP Floor Date']
        filter_col = 'Ground WP Floor %'
        date_col = 'Ground WP Floor Date'
    elif floor_type == "First floor Hollow Core":
        headers = ['villa', 'Zone', 'Cluster',
                   'First Floor %', 'First Floor Date']
        filter_col = 'First Floor %'
        date_col = 'First Floor Date'
    elif floor_type == "First Floor Wall Panel":
        headers = ['villa', 'Zone', 'Cluster',
                   'First WP Floor %', 'First WP Floor Date']
        filter_col = 'First WP Floor %'
        date_col = 'First WP Floor Date'
    elif floor_type == "Roof floor Hollow Core":
        headers = ['villa', 'Zone', 'Cluster',
                   'Roof Floor %', 'Roof Floor Date']
        filter_col = 'Roof Floor %'
        date_col = 'Roof Floor Date'
    elif floor_type == "Roof Floor Wall Panel":
        headers = ['villa', 'Zone', 'Cluster',
                   'Parapet WP Floor %', 'Parapet WP Floor Date']
        filter_col = 'Parapet WP Floor %'
        date_col = 'Parapet WP Floor Date'
    else:
        headers = []
        filter_col = ''
        date_col = ''
    return headers, filter_col, date_col


class FloorDataFilter(QMainWindow):
    def __init__(self, raw_data, date_columns):
        super().__init__()
        self.raw_data = raw_data
        self.date_columns = date_columns
        self.setWindowTitle('Floor Data Filter')
        self.setGeometry(100, 100, 800, 600)

        self.combo_floor = QComboBox(self)
        self.combo_floor.addItems(["Choose Level", "Ground Floor Wall Panel", "First floor Hollow Core", "First Floor Wall Panel",
                                   "Roof floor Hollow Core", "Roof Floor Wall Panel"])
        self.combo_floor.setGeometry(20, 20, 200, 30)

        self.combo_cluster = QComboBox(self)
        self.combo_cluster.addItems(
            ["Choose Cluster"] + [f"Cluster {i}" for i in range(1, 5)] + ["All Clusters"])
        self.combo_cluster.setGeometry(250, 20, 200, 30)
        self.combo_cluster.currentIndexChanged.connect(
            self.update_zones_and_dates)

        self.combo_zone = QComboBox(self)
        self.combo_zone.addItems(["Choose Zone"])
        self.combo_zone.setGeometry(480, 20, 200, 30)

        self.start_date_label = QLabel('Start Date', self)
        self.start_date_label.setGeometry(20, 70, 100, 30)
        self.start_date_entry = QDateEdit(self)
        self.start_date_entry.setGeometry(120, 70, 200, 30)
        self.start_date_entry.setCalendarPopup(True)
        self.start_date_entry.setDate(QDate.currentDate())

        self.end_date_label = QLabel('End Date', self)
        self.end_date_label.setGeometry(20, 120, 100, 30)
        self.end_date_entry = QDateEdit(self)
        self.end_date_entry.setGeometry(120, 120, 200, 30)
        self.end_date_entry.setCalendarPopup(True)
        self.end_date_entry.setDate(QDate.currentDate())

        self.filter_button = QPushButton('Filter Data', self)
        self.filter_button.setGeometry(20, 170, 300, 40)
        self.filter_button.clicked.connect(self.filter_data)

        self.table = QTableWidget(self)
        self.table.setGeometry(20, 230, 760, 350)
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.table.verticalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)

        self.show()

    def update_zones_and_dates(self):
        cluster = self.combo_cluster.currentText()
        if cluster == "All Clusters":
            self.combo_zone.clear()
            self.combo_zone.addItem("All Zones")
            self.update_date_range()
        else:
            self.update_zones()
            self.update_date_range()

    def update_zones(self):
        cluster = self.combo_cluster.currentText()
        zones = []
        if cluster == "Cluster 1":
            zones = ["Choose Zone"] + [f"Zone{i}" for i in range(1, 6)]
        elif cluster == "Cluster 2":
            zones = ["Choose Zone"] + [f"Zone{i}" for i in range(6, 11)]
        elif cluster == "Cluster 3":
            zones = ["Choose Zone"] + [f"Zone{i}" for i in range(11, 16)]
        elif cluster == "Cluster 4":
            zones = ["Choose Zone"] + [f"Zone{i}" for i in range(16, 21)]
        else:  # All Clusters
            zones = ["Choose Zone"]

        self.combo_zone.clear()
        self.combo_zone.addItems(zones)

    def update_date_range(self):
        min_date = self.raw_data[self.date_columns].min().min()
        max_date = self.raw_data[self.date_columns].max().max()

        self.start_date_entry.setDate(
            QDate(min_date.year, min_date.month, min_date.day))
        self.end_date_entry.setDate(
            QDate(max_date.year, max_date.month, max_date.day))

    def filter_data(self):
        floor_type = self.combo_floor.currentText()
        cluster = self.combo_cluster.currentText()
        zone = self.combo_zone.currentText()
        start_date = self.start_date_entry.date().toString("yyyy-MM-dd")
        end_date = self.end_date_entry.date().toString("yyyy-MM-dd")

        if floor_type == "Choose Level" or cluster == "Choose Cluster" or zone == "Choose Zone":
            QMessageBox.warning(self, "Incomplete Selection",
                                "Please complete all selections before filtering.")
            return

        filtered_data, headers = filter_data(
            self.raw_data, floor_type, cluster, zone, start_date, end_date)

        self.update_table(filtered_data, headers)

    def update_table(self, data, columns):
        self.table.setRowCount(0)
        self.table.setColumnCount(len(columns))
        self.table.setHorizontalHeaderLabels(columns)

        for i, row in data.iterrows():
            self.table.insertRow(self.table.rowCount())
            for j, col in enumerate(columns):
                item = QTableWidgetItem(str(row[col]))
                self.table.setItem(self.table.rowCount() - 1, j, item)

    def render_offscreen_and_save(self):
        image = QImage(self.size(), QImage.Format.Format_RGB32)
        painter = QPainter(image)
        self.render(painter, QPoint(0, 0))
        painter.end()
        image.save("output.png")
        print("Rendered image saved to output.png")


if __name__ == '__main__':
    main()

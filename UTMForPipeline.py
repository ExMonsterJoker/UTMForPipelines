import openpyxl
import os
import pandas as pd
import logging
from pathlib import Path
from datetime import datetime


def find_cell_in_range(sheet, search_text, start_row, end_row, start_col, end_col):
    """Find a cell containing specific text within a given range. Case-insensitive."""
    for row in range(start_row, end_row + 1):
        for col in range(start_col, end_col + 1):
            cell_value = sheet.cell(row=row, column=col).value
            if cell_value and search_text.upper() in str(cell_value).upper():
                return row, col
    return None, None


def find_column_by_header(sheet, header_text, header_area):
    """Find column number by header text in a specified header area."""
    start_row, end_row, start_col, end_col = header_area
    row, col = find_cell_in_range(sheet, header_text, start_row, end_row, start_col, end_col)
    return col if col else None


def determine_position(sheet, row, above_ground_col, lay_down_col, under_ground_col):
    """Determine the position ('Aboveground', 'Soil-to-air/water', 'Buried') based on '√' checkmarks."""
    if above_ground_col and sheet.cell(row=row, column=above_ground_col).value == '√':
        return 'Aboveground'
    if lay_down_col and sheet.cell(row=row, column=lay_down_col).value == '√':
        return 'Soil-to-air/water'
    if under_ground_col and sheet.cell(row=row, column=under_ground_col).value == '√':
        return 'Buried'
    return ''


def calculate_inspection_rate_ratio(sheet, data_area, nps_size, logger):
    """
    Calculate inspection rate ratio for each joint in Sheet 1.

    Args:
        sheet: Sheet 1 worksheet object.
        data_area: Tuple (start_row, end_row) for Sheet 1 data.
        nps_size: NPS (in) size value (Diameter) to determine the divisor.
        logger: The logging object.

    Returns:
        Dict mapping joint numbers to their averaged inspection rate ratios.
    """
    logger.info("Calculating inspection rate ratios...")

    # Determine divisor based on NPS size
    try:
        nps_value = float(nps_size) if nps_size else 0
        if nps_value < 4:
            divisor = 2
        elif 4 <= nps_value <= 12:
            divisor = 4
        else:  # nps_value > 12
            divisor = 6
        logger.info(f"NPS size: {nps_value}, using divisor: {divisor}")
    except (ValueError, TypeError):
        logger.warning(f"Invalid NPS size '{nps_size}', using default divisor of 4.")
        divisor = 4

    # Define the inspection columns (D to O)
    inspection_start_col = 4  # Column D
    inspection_end_col = 15  # Column O
    joint_col = 2  # Column B (joint identifier)

    joint_ratios = {}
    for row in range(data_area[0], data_area[1] + 1):
        joint_val = sheet.cell(row=row, column=joint_col).value
        if joint_val is not None:
            try:
                joint_num = int(joint_val)
                numeric_count = 0
                for col in range(inspection_start_col, inspection_end_col + 1):
                    cell_val = sheet.cell(row=row, column=col).value
                    if cell_val is not None and cell_val != "" and isinstance(cell_val, (int, float)):
                        numeric_count += 1

                ratio = numeric_count / divisor
                if joint_num not in joint_ratios:
                    joint_ratios[joint_num] = []
                joint_ratios[joint_num].append(ratio)
            except (ValueError, TypeError):
                continue  # Ignore non-integer joint values

    # Calculate average ratio for each joint
    joint_avg_ratios = {}
    for joint_num, ratios in joint_ratios.items():
        if ratios:
            avg_ratio = sum(ratios) / len(ratios)
            joint_avg_ratios[joint_num] = round(avg_ratio, 3)

    logger.info(f"Calculated inspection rates for {len(joint_avg_ratios)} joints.")
    return joint_avg_ratios


def setup_logging():
    """Set up logging to file and console."""
    log_filename = f"excel_processing_{datetime.now().strftime('%Y%m%d_%H%M%S')}.log"
    logging.basicConfig(
        level=logging.INFO,
        format='%(asctime)s - %(levelname)s - %(message)s',
        handlers=[
            logging.FileHandler(log_filename),
            logging.StreamHandler()
        ]
    )
    return logging.getLogger(__name__)


def process_excel_file(file_path, logger):
    """
    Processes a single Excel file according to the specified rules,
    extracting data from "TEMPALTE INSPEKSI" and "Visual" sheets.
    """
    logger.info(f"Processing: {file_path}")

    try:
        workbook = openpyxl.load_workbook(file_path, data_only=True)

        sheet1_name = "TEMPALTE INSPEKSI"
        sheet2_name = "Visual"

        if sheet1_name not in workbook.sheetnames or sheet2_name not in workbook.sheetnames:
            logger.error(f"Required sheets not found in {file_path}. Available: {workbook.sheetnames}")
            return None

        sheet1 = workbook[sheet1_name]
        sheet2 = workbook[sheet2_name]

        sheet1_header_area = (2, 23, 2, 29)  # B2:AC23
        sheet2_header_area = (1, 11, 1, 29)  # A1:AC11

        logger.info("Extracting header data from Sheet1...")
        finish_row, finish_col = find_cell_in_range(sheet1, 'Finish', *sheet1_header_area)
        inspection_date = sheet1.cell(row=finish_row, column=finish_col + 1).value if finish_row else None

        year_row, year_col = find_cell_in_range(sheet1, 'ESTIMATE YEAR BUILT', *sheet1_header_area)
        year_built = sheet1.cell(row=year_row, column=year_col + 2).value if year_row else None

        material_row, material_col = find_cell_in_range(sheet1, 'PIPE MATERIAL', *sheet1_header_area)
        pipe_material = sheet1.cell(row=material_row, column=material_col + 2).value if material_row else None

        total_joint_header_row, total_joint_header_col = find_cell_in_range(sheet1, 'RAW DATA INPUT',
                                                                            *sheet1_header_area)
        total_joint = sheet1.cell(row=total_joint_header_row,
                                  column=total_joint_header_col + 2).value if total_joint_header_row else None
        NPS_row, NPS_col = find_cell_in_range(sheet1, 'NOMINAL PIPE SIZE', *sheet1_header_area)
        NPS = sheet1.cell(row=NPS_row, column=NPS_col + 2).value if NPS_row else None

        if not total_joint:
            logger.warning("Could not find 'Total Joint' value from 'RAW DATA INPUT' header.")

        # Determine data range for Sheet1
        s1_start_row = None
        for row in range(1, sheet1.max_row + 1):
            if str(sheet1.cell(row=row, column=2).value) == '1':
                s1_start_row = row
                break

        s1_end_row = None
        if s1_start_row and total_joint:
            last_match_row = None
            consecutive_non_matches = 0
            for row in range(s1_start_row, sheet1.max_row + 1):
                cell_value = str(sheet1.cell(row=row, column=2).value)
                if cell_value == str(total_joint):
                    last_match_row = row
                    consecutive_non_matches = 0
                else:
                    consecutive_non_matches += 1
                if last_match_row is not None and consecutive_non_matches >= 5:
                    break
            s1_end_row = last_match_row

        if not (s1_start_row and s1_end_row):
            logger.error(
                "Could not determine data range for Sheet1. Check for start row ('1') and 'Total Joint' values in column B.")
            return None

        logger.info(f"Sheet1 data range determined: rows {s1_start_row} to {s1_end_row}")

        # Extract and aggregate data from Sheet1 data area
        min_thickness_dict, joint_types_dict, north_dict, east_dict = {}, {}, {}, {}

        thickness_col = find_column_by_header(sheet1, 'MINIMUM THICKNESS', sheet1_header_area)
        joint_types_col = find_column_by_header(sheet1, 'JOINT TYPES', sheet1_header_area)
        north_col = find_column_by_header(sheet1, 'NORTH', sheet1_header_area)
        east_col = find_column_by_header(sheet1, 'EAST', sheet1_header_area)

        joint_data_map = {}
        for row in range(s1_start_row, s1_end_row + 1):
            joint_val = sheet1.cell(row=row, column=2).value
            if joint_val is None: continue

            joint_num_str = str(joint_val)
            if joint_num_str not in joint_data_map:
                joint_data_map[joint_num_str] = {'thickness': [], 'types': set(), 'north': set(), 'east': set()}

            if thickness_col:
                thickness_val = sheet1.cell(row=row, column=thickness_col).value
                if thickness_val is not None:
                    try:
                        joint_data_map[joint_num_str]['thickness'].append(float(thickness_val))
                    except (ValueError, TypeError):
                        pass

            if joint_types_col:
                type_val = sheet1.cell(row=row, column=joint_types_col).value
                if type_val is not None: joint_data_map[joint_num_str]['types'].add(str(type_val))

            if north_col:
                north_val = sheet1.cell(row=row, column=north_col).value
                if north_val is not None: joint_data_map[joint_num_str]['north'].add(str(north_val))

            if east_col:
                east_val = sheet1.cell(row=row, column=east_col).value
                if east_val is not None: joint_data_map[joint_num_str]['east'].add(str(east_val))

        for joint_num, data in joint_data_map.items():
            if data['thickness']:
                min_thickness_dict[joint_num] = min(t for t in data['thickness'] if t > 0) if any(
                    t > 0 for t in data['thickness']) else 0
            if data['types']:
                joint_types_dict[joint_num] = ','.join(sorted(list(data['types'])))
            if data['north']:
                north_dict[joint_num] = ','.join(sorted(list(data['north'])))
            if data['east']:
                east_dict[joint_num] = ','.join(sorted(list(data['east'])))

        logger.info(f"Aggregated data for {len(joint_data_map)} unique joints from Sheet1.")

        logger.info("Extracting data from Sheet2...")
        total_length_row, total_length_col = find_cell_in_range(sheet2, 'Total Length (m)', *sheet2_header_area)
        total_length = sheet2.cell(row=total_length_row,
                                   column=total_length_col + 5).value if total_length_row else None

        s2_start_row = None
        for row in range(1, sheet2.max_row + 1):
            if str(sheet2.cell(row=row, column=1).value) == '1':
                s2_start_row = row
                break

        s2_end_row = None
        if s2_start_row and total_joint:
            for row in range(s2_start_row, sheet2.max_row + 1):
                if str(sheet2.cell(row=row, column=1).value) == str(total_joint):
                    s2_end_row = row
                    break

        if not (s2_start_row and s2_end_row):
            logger.error(
                "Could not determine data range for Sheet2. Check for start row ('1') and 'Total Joint' value in column A.")
            return None

        logger.info(f"Sheet2 data range determined: rows {s2_start_row} to {s2_end_row}")

        # --- NEW: Get NPS Size and Calculate Inspection Rate ---
        nps_size = NPS
        inspection_rate_dict = calculate_inspection_rate_ratio(
            sheet1, (s1_start_row, s1_end_row), nps_size, logger
        )

        # Find column positions in Sheet2
        pipe_span_col = find_column_by_header(sheet2, 'Pipe Span', sheet2_header_area)
        length_col = pipe_span_col + 1 if pipe_span_col else None  # Column right side of 'Pipe Span'
        remarks_col_s2 = find_column_by_header(sheet2, 'REMARKS', sheet2_header_area)
        above_ground_col = find_column_by_header(sheet2, 'Above Ground', sheet2_header_area)
        lay_down_col = find_column_by_header(sheet2, 'Lay Down', sheet2_header_area)
        under_ground_col = find_column_by_header(sheet2, 'Under Ground', sheet2_header_area)

        additional_columns = ['Double Pipe \n/Condom', 'Wrap', 'Coating', 'Un standart', 'Painting', 'Corr', 'Sleeve',
                              'Clamp', 'Isolation', 'Condom']
        additional_cols = {col_name: find_column_by_header(sheet2, col_name, sheet2_header_area) for col_name in
                           additional_columns}

        # Build final result table
        results = []
        for row in range(s2_start_row, s2_end_row + 1):
            joint_no_raw = sheet2.cell(row=row, column=1).value
            if not joint_no_raw: continue
            joint_no_str = str(joint_no_raw)

            additional_data = {col_name: sheet2.cell(row=row, column=col_num).value for col_name, col_num in
                               additional_cols.items() if col_num}

            result_row = {
                'Name of file': Path(file_path).name,
                'Inspection Date': inspection_date,
                'Year built': year_built,
                'Pipe Material': pipe_material,
                'Total Joint': total_joint,
                'Joint No': joint_no_str,
                'Minimum Thickness': min_thickness_dict.get(joint_no_str),
                'Joint Types': joint_types_dict.get(joint_no_str),
                'North Coordinate': north_dict.get(joint_no_str),
                'East Coordinate': east_dict.get(joint_no_str),
                'Total Length': total_length,
                'Diameter': sheet2.cell(row=row, column=2).value,
                'Pipe Span': sheet2.cell(row=row, column=pipe_span_col).value if pipe_span_col else None,
                'Length': sheet2.cell(row=row, column=length_col).value if length_col else None,
                'Remarks': sheet2.cell(row=row, column=remarks_col_s2).value if remarks_col_s2 else None,
                'Position': determine_position(sheet2, row, above_ground_col, lay_down_col, under_ground_col),
                'Inspection Rate': inspection_rate_dict.get(int(joint_no_raw)) if str(joint_no_raw).isdigit() else None,
                **additional_data
            }
            results.append(result_row)

        logger.info(f"Extracted {len(results)} rows of data from {Path(file_path).name}")
        return results

    except Exception as e:
        logger.error(f"An unexpected error occurred while processing {file_path}: {str(e)}", exc_info=True)
        return None


def main():
    """Main function to find, process, and save Excel files."""
    logger = setup_logging()
    logger.info("Starting Excel processing script...")

    input_folder = "Raw UTM"
    output_folder = "Output UTM"

    Path(output_folder).mkdir(exist_ok=True)
    input_path = Path(input_folder)
    if not input_path.exists():
        logger.error(f"Input folder '{input_folder}' does not exist! Please create it and add files.")
        return

    excel_files = list(input_path.glob("*.xlsx")) + list(input_path.glob("*.xls"))
    if not excel_files:
        logger.warning(f"No Excel files found in '{input_folder}'")
        return

    logger.info(f"Found {len(excel_files)} Excel files to process.")
    processed_count, failed_count = 0, 0

    for file_path in excel_files:
        results = process_excel_file(file_path, logger)
        if results:
            df = pd.DataFrame(results)

            # Define final column order, including the new Inspection Rate column
            all_required_cols = [
                'Name of file', 'Inspection Date', 'Year built', 'Pipe Material', 'Total Joint',
                'Joint No', 'Minimum Thickness', 'Joint Types', 'North Coordinate', 'East Coordinate',
                'Total Length', 'Diameter', 'Pipe Span', 'Length', 'Remarks', 'Position', 'Inspection Rate',
                'Double Pipe \n/Condom', 'Wrap', 'Coating', 'Un standart', 'Painting',
                'Corr', 'Sleeve', 'Clamp', 'Isolation', 'Condom'
            ]

            for col in all_required_cols:
                if col not in df.columns:
                    df[col] = None
            df = df[all_required_cols]

            output_file = Path(output_folder) / Path(file_path).name
            try:
                df.to_excel(output_file, index=False)
                logger.info(f"Successfully saved results to: {output_file}")
                processed_count += 1
            except Exception as e:
                logger.error(f"Failed to save Excel file {output_file}: {str(e)}")
                failed_count += 1
        else:
            logger.error(f"No data was extracted from {file_path}. It may be invalid or missing required data.")
            failed_count += 1

    logger.info("--- Processing Complete ---")
    logger.info(f"Summary: {processed_count} files succeeded, {failed_count} files failed.")
    print("\nProcessing Summary:")
    print(f"Successfully processed: {processed_count} files")
    print(f"Failed to process: {failed_count} files")
    print("Check the log file for detailed information.")


if __name__ == "__main__":
    main()

"""
This module extracts data from microstran excel outputs and determines member stresses based
on section geometry. Its intended use is for fatigue design.

To use, first export the required microstran files
Excel file (this contains information about members)
Results excel file (this contains loads on members)
these can be found by clicking
File > Export > Excel File
or
File > Export > Results Excel File
"""

import math
from collections import namedtuple
from openpyxl import load_workbook

# --------------INPUT HERE--------------------------------
EXCEL_FILE = "18240 Baroona Rd sign_10_members.xlsx"
RESULTS_EXCEL_FILE = "18240 Baroona Rd sign_10_results.xlsx"
FATIGUE_CASES = [18, 19]
SERVICE_CASES = None
STRESS_LIMIT = 27
MEMBER_STRESS_LIMIT_A = {
    24: 29,
    27: 29,
    30: 29,
    31: 29,
    33: 29,
    36: 29,
    116: 57,
    155: 29,
    180: 29,
    1983: 29,
    1995: 29,
    2209: 57,
}
MEMBER_STRESS_LIMIT_B = {
    24: 29,
    26: 29,
    27: 29,
    29: 29,
    30: 29,
    31: 29,
    32: 29,
    33: 29,
    35: 29,
    36: 29,
    38: 29,
    86: 57,
    108: 29,
    116: 29,
    180: 57,
    184: 57,
    271: 57,
    2208: 57,
}
# ----------------------------------------------------------------------


def get_section_names(excel_file):
    """Collects the section names from the Excel File and outputs two dictionaries:
    sec_to_name: maps section numbers to section names
    sec_axis: maps section numbers to axis X or Y in the microstran model"""

    wb = load_workbook(excel_file, data_only=True)
    ws = wb["Member Properties"]

    sec_to_name = {}
    sec_axis = {}
    headers = [cell.value for cell in next(ws.iter_rows())]
    _row = namedtuple("Row", headers)

    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row[0]:
            break
        row = _row(*row)
        sec_to_name[row.Cnp] = row.CsectName
        sec_axis[row.Cnp] = row.Caxis
    return sec_to_name, sec_axis


def get_member_names(excel_file, sec_to_name: dict):
    """Collects the member names from the Excel File and creates
    a dictionary mapping section numbers to member numbers

    Outputs:
    mem_to_name: mapping of member number to corresponding section name
    sec_to_mem: mapping of section number to member number
    mem_to_sec: mapping of member number to section number
    """
    wb = load_workbook(excel_file, data_only=True)
    ws = wb["Members"]

    mem_to_name = {}
    sec_to_mem = {}
    mem_to_sec = {}
    headers = [cell.value for cell in next(ws.iter_rows())]
    _row = namedtuple("Row", headers)

    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row[0]:
            break
        row = _row(*row)
        mem_to_name[row.Cm] = sec_to_name[row.Cns]
        mem_to_sec[row.Cm] = row.Cns
        sec_to_mem.setdefault(row.Cns, []).append(row.Cm)
    return mem_to_name, sec_to_mem, mem_to_sec


def get_section_properties():
    """Collects the area and section modulus from an excel file

    Outputs:
    mem_area: mapping of member number to section area
    mem_zx: mapping of member number to section modulus Zx
    mem_zy: mapping of member number to section modulus Zy
    """
    mem_area = {}
    mem_zx = {}
    mem_zy = {}
    wb = load_workbook("Section_size_Z.xlsx", data_only=True)
    ws = wb["Sections"]
    headers = [cell.value for cell in next(ws.iter_rows())]
    _row = namedtuple("Row", headers)

    for row in ws.iter_rows(values_only=True):  # start=1 → Excel row numbering
        if row[0] is None:
            break
        row = _row(*row)
        mem_area[row.Section] = row.Ag
        mem_zx[row.Section] = row.Zx
        mem_zy[row.Section] = row.Zy
    return mem_area, mem_zx, mem_zy


def get_stress(
    results_excel_file,
    all_members,
    axis,
    member_to_section,
    member_area,
    member_zx,
    member_zy,
    cases=None,
    stress_limit=0,
):
    """Computes the stress from the Results Excel File using the provided section geometry data.
    Has optional input cases which can reduce the number of cases observed.
    For example, fatigue load cases

    Output:
    stresses: mapping of member number to computed stress using hot area method
    """
    wb = load_workbook(results_excel_file, data_only=True)
    ws = wb["Member Forces"]

    headers = [cell.value for cell in next(ws.iter_rows())]
    _row = namedtuple("Row", headers)

    member_stress_a = {}
    member_stress_a_calc = {}
    member_stress_b = {}
    member_stress_b_calc = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] is None:
            break
        row = _row(*row)
        if cases and row.CaseNo not in cases:
            continue

        section_name = all_members[row.MemberNo]
        section_area = member_area[section_name]
        section_zx = member_zx[section_name]
        section_zy = member_zy[section_name]

        if axis[member_to_section[row.MemberNo]] == "Y":
            section_zx, section_zy = section_zy, section_zx

        stress_1 = (
            abs(row.Fxa) / section_area * 1e3
            + abs(row.Mya) / section_zx * 1e6
            + abs(row.Mza) / section_zy * 1e6
        )
        stress_2 = (
            abs(row.Fxb) / section_area * 1e3
            + abs(row.Myb) / section_zx * 1e6
            + abs(row.Mzb) / section_zy * 1e6
        )

        if abs(stress_1) > stress_limit:
            member_stress_a.setdefault(row.MemberNo, stress_1)
            member_stress_a[row.MemberNo] = max(member_stress_a[row.MemberNo], stress_1)
            member_stress_a_calc[row.MemberNo] = [row.CaseNo, row.Fxa, row.Mya, row.Mza]
        if abs(stress_2) > stress_limit:
            member_stress_b.setdefault(row.MemberNo, stress_2)
            member_stress_b[row.MemberNo] = max(member_stress_b[row.MemberNo], stress_2)
            member_stress_b_calc[row.MemberNo] = [row.CaseNo, row.Fxb, row.Myb, row.Mzb]
    return member_stress_a, member_stress_b, member_stress_a_calc, member_stress_b_calc


def output(cases=None, stress_limit=0):
    """Calls earlier methods"""
    all_sections, axis = get_section_names(EXCEL_FILE)
    all_members, _, member_to_section = get_member_names(EXCEL_FILE, all_sections)

    member_area, member_zx, member_zy = get_section_properties()

    stresses = get_stress(
        RESULTS_EXCEL_FILE,
        all_members,
        axis,
        member_to_section,
        member_area,
        member_zx,
        member_zy,
        cases,
        stress_limit,
    )

    return stresses


def main():
    """Main function for running the script"""
    stresses_fatigue_a, stresses_fatigue_b, fatigue_calcs_a, fatigue_calcs_b = output(
        FATIGUE_CASES, STRESS_LIMIT
    )
    stresses_max_a, stresses_max_b, max_calcs_a, max_calcs_b = output()
    sections, _ = get_section_names(EXCEL_FILE)
    _, section_to_member, _ = get_member_names(EXCEL_FILE, sections)

    print(f"Maximum member stresses at joints for load cases {FATIGUE_CASES}")
    for i, sec_num in section_to_member.items():
        print(f"Section number {i}: {sections[i]}")
        print("Associated microstran member numbers:")
        print(
            ",".join(
                [
                    str(key)
                    for key in set(stresses_fatigue_a) | set(stresses_fatigue_b)
                    if key in sec_num
                ]
            )
        )
        print("\n")
        print("End A:")
        for key, value in stresses_fatigue_a.items():
            if key in sec_num:
                # num_cycles = (
                #   17.4
                #   - math.sqrt(
                #       17.4**2 - 4 * 0.7 * (100 - 100 * value / stresses_max_a[key])
                #   )
                # ) / (2 * 0.7)
                print(
                    f"{key}: \t{value:.2f} MPa\t Max Value : {stresses_max_a[key]:.2f} MPa\t",
                    end="",
                )
                if key in MEMBER_STRESS_LIMIT_A:
                    print(
                        f"\tLimit {MEMBER_STRESS_LIMIT_A[key]} MPa,  {'OK' if (value < MEMBER_STRESS_LIMIT_A[key]) else 'NG'} "
                    )
                else:
                    print("\tNo Limit stress provided")
        print("\nEnd B:")
        for key, value in stresses_fatigue_b.items():
            if key in sec_num:
                # num_cycles = (
                #    17.4
                #    - math.sqrt(
                #        17.4**2 - 4 * 0.7 * (100 - 100 * value / stresses_max_b[key])
                #    )
                # ) / (2 * 0.7)
                print(
                    f"{key}: \t{value:.2f} MPa\t Max Value : {stresses_max_b[key]:.2f} MPa\t",
                    end="",
                )
                if key in MEMBER_STRESS_LIMIT_B:
                    print(
                        f"\tLimit {MEMBER_STRESS_LIMIT_B[key]} MPa,  {'OK' if (value < MEMBER_STRESS_LIMIT_B[key]) else 'NG'}"
                    )
                else:
                    print("\tNo Limit stress provided")
        print("\n")


if __name__ == "__main__":
    main()

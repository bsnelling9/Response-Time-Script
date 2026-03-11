from pathlib import Path
from response_time import process_folder, process_all_folders, build_output_excel

BASE_PATH = Path(
    r"M:\Anfield Sensors\Engineering\R and D Files"
    r"\PRJ2095 PARKER RATIOMETRIC AMP COMPACT\Test Results\Cpk\Response time"
)


def ask_user_mode():
    """Prompts the user to select single folder or all folders."""
    print("=" * 50)
    print("  Response Time Calculator")
    print("=" * 50)
    print("\nOptions:")
    print("  1. Process a specific folder (e.g. Group1_DUT0)")
    print("  2. Process all folders")
    print()

    while True:
        choice = input("Enter 1 or 2: ").strip()
        if choice in ("1", "2"):
            return int(choice)
        print("Invalid input. Please enter 1 or 2.")


def run_single_folder():
    """Prompts for a folder name and processes it."""
    folder_name = input("\nEnter folder name (e.g. Group1_DUT0): ").strip()
    folder_path = BASE_PATH / folder_name

    if not folder_path.exists():
        print(f"Folder not found: {folder_path}")
        return

    result = process_folder(folder_path)

    if result is None:
        print(f"No Analog CSV found in {folder_name}.")
        return

    results = {folder_name: result}

    print(f"\n{folder_name}: {len(result)} cycle(s)")
    for i, cycle in enumerate(result, start=1):
        print(f"  Cycle {i}: NoShok {cycle['noshok_psi']:.2f} PSI at {cycle['noshok_time']:.6f}s | "
              f"ASI {cycle['asi_psi']:.2f} PSI at {cycle['asi_time']:.6f}s | "
              f"Response Time: {cycle['response_time']:.6f} s")

    output_path = BASE_PATH / "Response Time Data.xlsx"
    build_output_excel(results, output_path)
    print(f"\nOutput saved to: {output_path}")


def run_all_folders():
    """Processes every Group_DUT folder and reports missing CSVs."""
    results, missing_csv, error_folders = process_all_folders(BASE_PATH)

    if not results:
        print("\nNo data was processed.")
        return

    output_path = BASE_PATH / "Response Time Data.xlsx"
    build_output_excel(results, output_path)
    print(f"\nOutput saved to: {output_path}")
    print(f"Processed {len(results)} folder(s) successfully.")

    if missing_csv:
        print(f"\nFolders missing Analog CSV ({len(missing_csv)}):")
        for name in missing_csv:
            print(f"  - {name}")

    if error_folders:
        print(f"\nFolders with errors ({len(error_folders)}):")
        for name, err in error_folders:
            print(f"  - {name}: {err}")


def main():
    if not BASE_PATH.exists():
        print(f"Base path not found: {BASE_PATH}")
        print("Please verify the path and try again.")
        return

    choice = ask_user_mode()

    if choice == 1:
        run_single_folder()
    else:
        run_all_folders()

    print("\nDone!")


if __name__ == "__main__":
    main()
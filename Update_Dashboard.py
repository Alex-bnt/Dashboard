from __future__ import annotations

import argparse
import os
import subprocess
import sys
import time
from pathlib import Path


STREAMLIT_THEME_ARGS = [
    "--theme.base=dark",
    "--theme.primaryColor=#00A0E3",
    "--theme.backgroundColor=#0B1220",
    "--theme.secondaryBackgroundColor=#0E1422",
    "--theme.textColor=#F4FAFF",
    "--theme.font=sans serif",
]


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description=(
            "Update Alpha Fixed Income Dashboard dependencies."
        )
    )

    parser.add_argument(
        "--python",
        required=True,
        dest="python_executable",
    )

    parser.add_argument(
        "--project-dir",
        required=True,
        type=Path,
    )

    parser.add_argument(
        "--requirements",
        required=True,
        type=Path,
    )

    return parser.parse_args()


def _clear_console() -> None:
    if os.name == "nt":
        os.system("cls")
    else:
        os.system("clear")


def _print_progress(
    progress: int,
    title: str,
    detail: str = "",
) -> None:
    progress = max(0, min(progress, 100))

    width = 42
    filled = int(width * progress / 100)
    bar = "█" * filled + "░" * (width - filled)

    print()
    print(f"[{bar}] {progress:3d}%")
    print(title)

    if detail:
        print(detail)

    print()


def _print_header() -> None:
    _clear_console()

    print("=" * 68)
    print(" Alpha Fixed Income Dashboard - Dependency Update")
    print("=" * 68)
    print()
    print(
        "Only missing or incompatible dependencies will be updated."
    )
    print(
        "Packages already aligned with the dashboard standard "
        "will not be reinstalled."
    )
    print()
    print("Please do not close this window.")
    print()


def _stream_process_output(
    process: subprocess.Popen[str],
) -> int:
    """
    Affiche la sortie pip en direct.

    La progression est indicative, car pip ne fournit pas toujours
    un pourcentage global fiable pour plusieurs packages.
    """
    progress = 25

    if process.stdout is None:
        return process.wait()

    for raw_line in process.stdout:
        line = raw_line.rstrip()

        if not line:
            continue

        print(line, flush=True)

        lower_line = line.lower()

        if (
            "collecting" in lower_line
            or "looking in indexes" in lower_line
        ):
            progress = min(progress + 2, 55)

        elif (
            "installing collected packages" in lower_line
            or "preparing metadata" in lower_line
        ):
            progress = max(progress, 60)

        elif (
            "uninstalling" in lower_line
            or "attempting uninstall" in lower_line
        ):
            progress = max(progress, 70)

        elif "successfully installed" in lower_line:
            progress = 92

        elif (
            "requirement already satisfied" in lower_line
            or "already satisfied" in lower_line
        ):
            progress = max(progress, 50)

        _print_progress(
            progress,
            "Checking dashboard dependencies...",
            (
                "Only missing or incompatible packages are "
                "being installed or updated."
            ),
        )

    return process.wait()


def _build_pip_command(
    python_executable: str,
    requirements_file: Path,
) -> list[str]:
    """
    Construit la commande pip de mise à niveau minimale.

    Important :
    - pas de --upgrade global ;
    - pip conserve les packages déjà conformes ;
    - les packages absents ou incompatibles sont installés/mis à jour ;
    - les dépendances transitives ne sont mises à jour que si nécessaire.
    """
    return [
        python_executable,
        "-m",
        "pip",
        "install",
        "--requirement",
        str(requirements_file),
        "--upgrade-strategy",
        "only-if-needed",
        "--disable-pip-version-check",
        "--no-input",
        "--progress-bar",
        "on",
    ]


def _start_dashboard(
    python_executable: str,
    project_dir: Path,
) -> subprocess.Popen[bytes]:
    dashboard_file = project_dir / "Dashboard.py"

    if not dashboard_file.exists():
        raise FileNotFoundError(
            f"Dashboard.py not found: {dashboard_file}"
        )

    environment = os.environ.copy()
    environment["STREAMLIT_RUN"] = "1"

    command = [
        python_executable,
        "-m",
        "streamlit",
        "run",
        str(dashboard_file),
        "--server.headless=true",
        *STREAMLIT_THEME_ARGS,
    ]

    if os.name == "nt":
        detached_flags = (
            subprocess.DETACHED_PROCESS
            | subprocess.CREATE_NEW_PROCESS_GROUP
        )

        return subprocess.Popen(
            command,
            cwd=str(project_dir),
            env=environment,
            stdin=subprocess.DEVNULL,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            creationflags=detached_flags,
            close_fds=True,
        )

    return subprocess.Popen(
        command,
        cwd=str(project_dir),
        env=environment,
        stdin=subprocess.DEVNULL,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
        start_new_session=True,
        close_fds=True,
    )


def main() -> int:
    args = parse_args()

    python_executable = args.python_executable
    project_dir = args.project_dir.resolve()
    requirements_file = args.requirements.resolve()

    log_file = (
        project_dir
        / "data"
        / "dashboard_update.log"
    )

    log_file.parent.mkdir(
        parents=True,
        exist_ok=True,
    )

    def write_log(message: str) -> None:
        timestamp = time.strftime(
            "%Y-%m-%d %H:%M:%S"
        )

        with log_file.open(
            "a",
            encoding="utf-8",
        ) as log:
            log.write(
                f"[{timestamp}] {message}\n"
            )

    try:
        _print_header()

        write_log("Updater started.")
        write_log(f"Python: {python_executable}")
        write_log(f"Project directory: {project_dir}")
        write_log(f"Requirements: {requirements_file}")
        write_log(
            "Install mode: minimal update "
            "(no global --upgrade, only-if-needed strategy)."
        )

        _print_progress(
            5,
            "Preparing the update...",
            "Checking the local dashboard configuration.",
        )

        if not requirements_file.exists():
            message = (
                "Requirements file not found: "
                f"{requirements_file}"
            )

            print(message)
            write_log(f"ERROR: {message}")
            input("\nPress Enter to close...")
            return 1

        # Laisse le processus Streamlit parent se fermer.
        _print_progress(
            15,
            "Closing the current dashboard...",
            "The application will restart automatically.",
        )
        time.sleep(2)

        pip_command = _build_pip_command(
            python_executable=python_executable,
            requirements_file=requirements_file,
        )

        write_log(
            "Pip command: "
            + subprocess.list2cmdline(pip_command)
        )

        _print_progress(
            25,
            "Checking dashboard dependencies...",
            (
                "Already compliant packages are kept unchanged. "
                "Only missing or incompatible packages are processed."
            ),
        )

        print("-" * 68)
        print()

        process = subprocess.Popen(
            pip_command,
            cwd=str(project_dir),
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            text=True,
            encoding="utf-8",
            errors="replace",
            bufsize=1,
        )

        return_code = _stream_process_output(process)

        print()
        print("-" * 68)

        if return_code != 0:
            message = (
                "Dependency update failed with exit code "
                f"{return_code}."
            )

            print()
            print(message)
            print(
                "Detailed log available here:\n"
                f"{log_file}"
            )

            write_log(message)
            input("\nPress Enter to close...")
            return return_code

        write_log(
            "Dependencies checked successfully."
        )

        _print_progress(
            96,
            "Restarting the dashboard...",
            (
                "Launching Streamlit with the current "
                "environment and theme."
            ),
        )

        _start_dashboard(
            python_executable=python_executable,
            project_dir=project_dir,
        )

        write_log(
            "Dashboard restarted successfully."
        )

        _print_progress(
            100,
            "Update completed successfully.",
            (
                "Only missing or incompatible dependencies "
                "were installed or updated."
            ),
        )

        print(
            "This window will close automatically."
        )

        time.sleep(2)
        return 0

    except Exception as exc:
        message = f"Unexpected updater error: {exc}"

        print()
        print(message)
        print(
            "Detailed log available here:\n"
            f"{log_file}"
        )

        write_log(message)
        input("\nPress Enter to close...")
        return 1


if __name__ == "__main__":
    raise SystemExit(main())

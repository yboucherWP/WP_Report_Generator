import multiprocessing

from report_generator import launch_gui


def main() -> None:
    multiprocessing.freeze_support()
    launch_gui()


if __name__ == "__main__":
    main()

import sys


def run():
    # The packaged app runs AI scripts by starting a copy of itself with --run-script.
    if len(sys.argv) >= 3 and sys.argv[1] == "--run-script":
        from excel_agent import runner
        sys.exit(runner.main(sys.argv[2]))
    from excel_agent import app
    app.main()


if __name__ == "__main__":
    run()

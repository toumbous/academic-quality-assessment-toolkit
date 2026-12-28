"""Command line entry point."""
import argparse
from pathlib import Path
from .core import ExportError
from .demo import create_demo
from .pipeline import run_pipeline


def main():
    parser = argparse.ArgumentParser(description="Academic Quality Assessment Toolkit")
    sub = parser.add_subparsers(dest="command", required=True)
    demo = sub.add_parser("demo", help="Generate fictional inputs and a local sample report")
    demo.add_argument("--workspace", type=Path, required=True, help="New or empty destination")
    run = sub.add_parser("report", help="Process survey exports locally")
    run.add_argument("--input", type=Path, required=True)
    run.add_argument("--output", type=Path, required=True)
    run.add_argument("--title", default="Course evaluation report")
    run.add_argument("--year", required=True, help="Academic year label, supplied by analyst")
    run.add_argument("--intro", type=Path)
    run.add_argument("--ai", action="store_true", help="Explicit consent to send restricted aggregate statistics to OpenAI")
    run.add_argument("--model")
    sub.add_parser("gui", help="Open the local desktop interface (AI disabled)")
    args = parser.parse_args()
    try:
        if args.command == "demo":
            if args.workspace.exists() and any(args.workspace.iterdir()):
                raise FileExistsError("Use a new or empty demo workspace")
            source = create_demo(args.workspace / "input")
            run_pipeline(source, args.workspace / "output", title="Course evaluation report",
                         year="Illustrative academic year", synthetic=True)
        elif args.command == "gui":
            from .gui import launch
            launch()
        else:
            run_pipeline(args.input, args.output, title=args.title, year=args.year,
                         intro=args.intro, allow_ai=args.ai, model=args.model)
    except (ExportError, ValueError, OSError, RuntimeError) as exc:
        parser.exit(1, f"Error: {exc}\n")


if __name__ == "__main__":
    main()

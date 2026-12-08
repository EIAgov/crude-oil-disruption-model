"""
Oil Market Disruption Model — CLI Entry Point

Usage:
    python disruption_model.py                          # uses default input/output paths
    python disruption_model.py -f path/to/params.xlsx
    python disruption_model.py -f path/to/params.xlsx -o path/to/output/

Supply/demand and short/long-term flags are read from the Scenario tab of the input file.
"""
# AI-assisted: Claude Sonnet 4.6, model ID claude-sonnet-4-6
import argparse
import os
import sys

_HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, _HERE)

from input_reader import load_period_inputs, load_scenario_params  # noqa: E402
from model_engine import run_model  # noqa: E402
from output_writer import print_results, write_excel  # noqa: E402

_DEFAULT_PARAMS = os.path.join(_HERE, '..', 'input', 'disruption_parameters.xlsx')
_DEFAULT_OUTPUT = os.path.join(_HERE, '..', 'output')


def main() -> None:
    parser = argparse.ArgumentParser(description="EIA Oil Market Disruption Model")
    parser.add_argument("-f", "--file",   default=_DEFAULT_PARAMS,
                        help="Path to disruption_parameters.xlsx")
    parser.add_argument("-o", "--output", default=_DEFAULT_OUTPUT,
                        help="Output directory (default: output/)")
    args = parser.parse_args()

    params_file = os.path.realpath(args.file)
    output_dir  = os.path.realpath(args.output)

    print()
    print("=" * 60)
    print("  OIL MARKET DISRUPTION MODEL")
    print("=" * 60)

    if not os.path.isfile(params_file):
        print(f"\nERROR: Input file not found: '{params_file}'")
        print("Run 'python create_input_files.py' first to generate the input files.")
        sys.exit(1)

    print("\nLoading input files...")
    try:
        params = load_scenario_params(params_file)
        all_period_inputs = [load_period_inputs(params_file, i) for i in range(4)]
    except (ValueError, FileNotFoundError) as exc:
        print(f"\nERROR reading inputs: {exc}")
        sys.exit(1)

    print(f"  Scenario : {params.scenario_name}")
    print(f"  Date     : {params.disruption_date.strftime('%m/%Y')}")
    print(f"  Crude    : {params.crude_price_bau:.2f} $/Bbl")
    print(f"  Type     : {'Supply' if params.supply_caused else 'Demand'}-caused, "
          f"{'short' if params.short_term else 'long'}-term")

    print("\nRunning model...")
    try:
        results = run_model(params, all_period_inputs,
                            supply_caused=params.supply_caused,
                            short_term=params.short_term)
    except Exception as exc:
        print(f"\nERROR during calculation: {exc}")
        sys.exit(1)

    print_results(results, params, params.supply_caused, params.short_term)
    write_excel(results, params, params.supply_caused, params.short_term, output_dir)


if __name__ == "__main__":
    main()

import argparse
from utils import setup_logging, SettingsManager
from ui import run_app

def parse_args():
    p = argparse.ArgumentParser(description="PDB Analyzer - Analyse et Rapports")
    p.add_argument("--debug", action="store_true", help="Activer les logs détaillés en console")
    return p.parse_args()

def main():
    args = parse_args()
    setup_logging(debug=args.debug)
    settings = SettingsManager()
    run_app(settings=settings)

if __name__ == "__main__":
    main()
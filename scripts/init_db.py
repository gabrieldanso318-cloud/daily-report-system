"""Initialize the database schema and optionally seed a default facility.

Usage (from daily_report_system/):
    .venv/bin/python -m scripts.init_db
    .venv/bin/python -m scripts.init_db --seed-sample
"""

import argparse

from sqlalchemy import select

from app.config import get_settings
from app.db.models import Facility
from app.db.session import build_engine, build_session_factory, init_db, session_scope


def main() -> None:
    parser = argparse.ArgumentParser(description="Initialize database tables.")
    parser.add_argument(
        "--seed-sample",
        action="store_true",
        help="Register the sample FPSO facility if it does not already exist.",
    )
    args = parser.parse_args()

    settings = get_settings()
    engine = build_engine(settings.database_url)
    init_db(engine)
    print(f"Database initialized at: {settings.database_url}")

    if args.seed_sample:
        factory = build_session_factory(engine)
        with session_scope(factory) as session:
            existing = session.scalar(
                select(Facility).where(Facility.code == "SAMPLE-FPSO")
            )
            if existing is None:
                session.add(
                    Facility(
                        code="SAMPLE-FPSO",
                        name="Sample Offshore FPSO Field",
                        facility_type="FPSO",
                        default_oil_unit="stb/d",
                        default_gas_unit="MMscf/d",
                        default_water_unit="bwpd",
                        timezone="UTC",
                    )
                )
                print("Seeded facility: SAMPLE-FPSO")
            else:
                print("Facility SAMPLE-FPSO already exists.")


if __name__ == "__main__":
    main()

import getpass
import json
import sys
from pathlib import Path

from hdbcli import dbapi


def _load_defaults():
    cfg_path = Path(__file__).resolve().parent / "config" / "config.json"
    if cfg_path.is_file():
        with cfg_path.open("r", encoding="utf-8") as handle:
            return json.load(handle).get("hana", {})
    return {}


def main() -> int:
    defaults = _load_defaults()
    host = defaults.get("host") or input("HANA Host: ").strip()
    port = int(defaults.get("port") or input("HANA Port [30015]: ").strip() or "30015")
    user = defaults.get("user") or input("HANA User: ").strip()
    schema = defaults.get("schema") or input("HANA Schema: ").strip()

    print("Python version:", sys.version)
    print("Testing SAP HANA connection...")
    print("Server:", host)
    print("Port:", port)
    print("User:", user)

    password = getpass.getpass("Enter HANA password: ")
    connection = None
    try:
        connection = dbapi.connect(
            address=host,
            port=port,
            user=user,
            password=password,
            connectTimeout=int(float(defaults.get("connect_timeout", 30)) * 1000),
        )
        print("\nSUCCESS: Connected to SAP HANA.")
        cursor = connection.cursor()
        try:
            cursor.execute("SELECT CURRENT_USER, CURRENT_SCHEMA FROM DUMMY")
            result = cursor.fetchone()
            print("Current User:", result[0])
            print("Current Schema:", result[1])
            if schema:
                cursor.execute(
                    "SELECT SCHEMA_NAME FROM SYS.SCHEMAS WHERE SCHEMA_NAME = ?",
                    (schema,),
                )
                print(f"{schema} Schema Visible:", bool(cursor.fetchone()))
        finally:
            cursor.close()
        return 0
    except Exception as error:
        print("\nFAILED: SAP HANA connection unsuccessful.")
        print(type(error).__name__)
        print(str(error))
        return 1
    finally:
        if connection:
            connection.close()
            print("\nConnection closed.")


if __name__ == "__main__":
    raise SystemExit(main())

"""A conceptual Azure web application, not an infrastructure deployment."""

import argparse
from pathlib import Path

from archkit import Deck


def build_deck(icons="icons"):
    deck = Deck("Azure architecture | Conceptual reference", icons=icons)
    sheet = deck.sheet(
        "Azure reference architecture",
        "Web application with managed identity",
        "Request flow, data access, secrets and optional diagnostics",
        "Conceptual architecture, not a deployment or security guarantee.\n"
        "1. A client sends an HTTPS request to Application Gateway.\n"
        "2. The gateway forwards the request to App Service.\n"
        "3. The application reads and writes Azure SQL data.\n"
        "The dotted identity line represents managed-identity authorization "
        "for Key Vault secret access, not an authentication protocol trace.\n"
        "The dashed line represents optional diagnostic export to Azure Monitor.\n"
        "The application resource group is an organizational boundary, not a VNet. "
        "Subnets, private endpoints, DNS and access policies need a separate design.",
    )
    sheet.box("subscription", "subscription", 2.2, 1.3, 10.4, 5.2,
              title="Application subscription")
    sheet.box("application", "boundary", 2.5, 2.0, 9.8, 2.5,
              title="Application resource group")
    sheet.node("client", "Users", 1.15, 3.0, "Client")
    sheet.node("gateway", "Application-Gateways", 3.5, 3.0,
               ["Application", "Gateway"])
    sheet.node("app", "App-Services", 6.3, 3.0, "App Service")
    sheet.node("database", "SQL-Database", 10.1, 3.0, "Azure SQL")
    sheet.node("secrets", "Key-Vaults", 6.3, 5.5, "Key Vault")
    sheet.node("monitor", "Monitor", 10.1, 5.5, "Azure Monitor", optional=True)
    sheet.flow("client", "gateway", label="HTTPS", n=1)
    sheet.flow("gateway", "app", label="Request", n=2)
    sheet.flow("app", "database", label="Read / write", both=True, n=3)
    sheet.flow("app", "secrets", kind="identity", label="Managed identity")
    sheet.flow("app", "monitor", kind="optional", label="Diagnostics",
               turn_y=4.8, shift=(0.12, 0))
    return deck


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--icons", type=Path, default=Path("icons"),
                        help="Folder containing the PNG names listed in README")
    parser.add_argument("--output", type=Path, default=Path("output") / "azure-web-app.pptx")
    args = parser.parse_args()
    args.output.parent.mkdir(parents=True, exist_ok=True)
    problems = build_deck(args.icons).save(args.output)
    return 1 if problems else 0


if __name__ == "__main__":
    raise SystemExit(main())

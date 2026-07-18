import click


@click.command("audit-app-info")
def audit_app_info():
    click.echo("DagaarSoft Open AI Auditor app is installed.")


commands = [audit_app_info]

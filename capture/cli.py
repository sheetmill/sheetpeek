"""The capture scripts' command lines: an explicit action, parsed with ``argparse``.

A script that can drive Excel does nothing to it without its action. ``--help`` prints the
script's usage (its docstring) and exits, and a missing action or an unknown argument is an error
that leaves Excel alone. Read a script's source to learn its usage; never run it to find out.

Each script names its actions and their arguments::

    args = cli.parse(argv, __doc__, {"build": cli.FOLDER, "run": cli.groups(GROUPS), "read": ()})
    if args.action == "build":
        ...
"""

from __future__ import annotations

import argparse
from collections.abc import Iterable, Mapping, Sequence
from pathlib import Path
from typing import Any

Argument = tuple[str, dict[str, Any]]

FOLDER: tuple[Argument, ...] = (("folder", {"type": Path, "help": "where the workbook goes"}),)


def groups(
    names: Iterable[str],
    *,
    required: bool = False,
    alone: Iterable[str] = (),
    metavar: str = "GROUP",
) -> tuple[Argument, ...]:
    """Group names, each one of ``names``; none given means the script's default groups unless
    ``required``. A name in ``alone`` (a variant of the whole run, such as ``light``) is given
    by itself.

    The names are checked by :func:`parse`, not by ``choices``: Python 3.11's ``argparse``
    refuses an empty list against ``choices``.
    """
    rule = (tuple(names), tuple(alone))
    options = {"nargs": "+" if required else "*", "metavar": metavar, "_known": rule}
    return (("groups", options),)


def parse(
    argv: Sequence[str], doc: str | None, actions: Mapping[str, Sequence[Argument]]
) -> argparse.Namespace:
    """Parse ``argv`` into ``action`` and that action's arguments, or exit (0 for ``--help``,
    2 for a missing action or an unknown argument)."""
    parser = argparse.ArgumentParser(
        description=doc, formatter_class=argparse.RawDescriptionHelpFormatter
    )
    sub = parser.add_subparsers(dest="action", required=True, metavar="ACTION")
    checks: dict[str, tuple[str, tuple[str, ...], tuple[str, ...]]] = {}
    for action, arguments in actions.items():
        command = sub.add_parser(action)
        for name, options in arguments:
            options = dict(options)
            if "_known" in options:
                known, alone = options.pop("_known")
                checks[action] = (name, known, alone)
                parts = [f"any of: {', '.join(known)}"] if known else []
                parts += [f"or alone, one of: {', '.join(alone)}"] if alone else []
                options["help"] = "; ".join(parts)
            command.add_argument(name, **options)
    args = parser.parse_args(list(argv))
    if args.action in checks:
        name, known, alone = checks[args.action]
        given = getattr(args, name)
        unknown = [g for g in given if g not in known and g not in alone]
        if unknown:
            parser.error(f"unknown {name}: {', '.join(unknown)} (known: {', '.join(known)})")
        if len(given) > 1 and set(given) & set(alone):
            parser.error(f"{', '.join(alone)}: given alone")
    return args

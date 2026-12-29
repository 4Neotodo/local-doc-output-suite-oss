"""Module smoke entry point for the development foundation."""

FOUNDATION_STATUS = (
    "local-doc-output foundation self-check: ready "
    "(development only; not a business runtime)"
)


def main() -> int:
    """Report that the development foundation can be loaded."""
    print(FOUNDATION_STATUS)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

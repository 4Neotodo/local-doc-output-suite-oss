# Source: monthly_trucking_fee_audit@adf043d8
"""独立报关费月结账单整理规格包。"""


def create_spec_package(descriptor):
    from .implementation import IndependentCustomsFeeSettlementPackage
    return IndependentCustomsFeeSettlementPackage(descriptor)

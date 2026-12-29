"""月结拖车费核对规格包。"""


def create_spec_package(descriptor):
    from .implementation import MonthlyTruckingFeeAuditPackage
    return MonthlyTruckingFeeAuditPackage(descriptor)

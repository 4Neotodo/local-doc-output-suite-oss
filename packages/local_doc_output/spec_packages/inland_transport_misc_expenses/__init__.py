"""内陆运输和杂费明细整理规格包。"""


def create_spec_package(descriptor):
    from .implementation import InlandTransportMiscExpensesPackage

    return InlandTransportMiscExpensesPackage(descriptor)

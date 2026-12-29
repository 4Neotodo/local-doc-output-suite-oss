"""货代费用审核与内部请款规格包。"""

from __future__ import annotations

from .implementation import FreightForwarderFeeAuditPackage


def create_spec_package(descriptor):
    return FreightForwarderFeeAuditPackage(descriptor)

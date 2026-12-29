from .implementation import PackingMasterPackage, validate_state_compatibility_v1


def create_spec_package(descriptor):
    return PackingMasterPackage(descriptor)

"""Read the original Residential dataset published by Hogan-cyber/Real-Estate-Data.

The pandas interface, schema, groups and Arrow reader are adapted from
hk-property-data 0.6.3 (commit 00c856dde0b94d6a9e49be93d3df48b02a1510fe).
The Residential publisher maintains the separate data source and its release schedule.
"""
from .cloud import CloudDataError, SourceDataWarning
from .residential import (
    clear_residential_cache,
    connect_residential,
    fetch_residential,
    fetch_residential_status,
    iter_residential,
    residential_cache_info,
    residential_url,
)
from .residential_frame import Residential

__all__ = [
    "Residential", "clear_residential_cache", "connect_residential",
    "fetch_residential", "fetch_residential_status", "iter_residential",
    "residential_cache_info", "residential_url", "CloudDataError",
    "SourceDataWarning",
]

"""Functions that need an external service: frozen at Excel's cached value in native mode.

They can't run without Excel's add-ins, servers or Microsoft's cloud (Bloomberg BDH, RTD
servers, OLAP cubes, Python in Excel) or without a script that fetches a raw response
(WEBSERVICE; STOCKHISTORY's data source differs from GOOGLEFINANCE's). Native mode writes
the value Excel last calculated and a cell note saying so; the other modes leave them as
they are.
"""

FROZEN = {
    "WEBSERVICE", "STOCKHISTORY", "BDH", "BDP", "BDS", "RTD", "CALL", "REGISTER.ID",
    "CUBEVALUE", "CUBEMEMBER", "CUBESET", "CUBESETCOUNT", "CUBERANKEDMEMBER", "CUBEMEMBERPROPERTY", "CUBEKPIMEMBER",
    "PY", "PYTHON_STR", "PYTHON_TYPE", "PYTHON_TYPENAME",
}
NOTE = "Frozen at Excel's value: {fn} needs an external service, which a Sheet can't call without a script."


def frozen_in(names):
    """The frozen functions among a formula's function names."""
    return sorted(set(names) & FROZEN)

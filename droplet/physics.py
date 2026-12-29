"""Fluid properties and the dimensionless groups of droplet impact (SI units)."""

from dataclasses import dataclass
from math import sqrt


@dataclass(frozen=True)
class Fluid:
    rho: float    # density, kg/m^3
    sigma: float  # surface tension, N/m


FLUIDS = {
    "water": Fluid(997.0, 0.0707),
    "800ppm": Fluid(998.0, 0.0707),
    "2000ppm": Fluid(998.0, 0.072),
    "4000ppm": Fluid(998.0, 0.072),
    "6000ppm": Fluid(998.0, 0.072),
    "10000ppm": Fluid(1002.0, 0.074),
}


@dataclass(frozen=True)
class Impact:
    """One impact: a drop of diameter d (m) hitting the plate at speed u (m/s)."""

    fluid: Fluid
    d: float
    u: float

    @property
    def weber(self) -> float:
        return self.fluid.rho * self.u**2 * self.d / self.fluid.sigma

    @property
    def tau_rho(self) -> float:
        """Inertial time D/U."""
        return self.d / self.u

    @property
    def tau_gamma(self) -> float:
        """Capillary time sqrt(rho D^3 / sigma)."""
        return sqrt(self.fluid.rho * self.d**3 / self.fluid.sigma)

    @property
    def force(self) -> float:
        """Inertial force rho U^2 D^2."""
        return self.fluid.rho * self.u**2 * self.d**2


def equivalent_diameter(dh: float, dv: float) -> float:
    """Diameter of the sphere with the volume of a spheroid of axes dh, dh, dv."""
    return (dh**2 * dv) ** (1 / 3)

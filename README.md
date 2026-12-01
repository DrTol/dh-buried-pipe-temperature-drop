# Steady-State Temperature Drop in Buried District Heating Pipes using Excel/VBA

**Excel/VBA tool for estimating the outlet temperature and steady-state temperature drop of a buried, pre-insulated single steel pipe used in district heating and other hot-water distribution systems.**

[![DOI](https://zenodo.org/badge/DOI/10.5281/zenodo.2550093.svg)](https://doi.org/10.5281/zenodo.2550093)
[![ko-fi](https://ko-fi.com/img/githubbutton_sm.svg)](https://ko-fi.com/F2F01JB1KE)

This repository is relevant to **district heating pipe heat loss, buried pre-insulated pipes, thermal distribution losses, pipe outlet temperature, steady-state heat transfer, hydronic networks, Excel engineering tools, and VBA-based thermal calculations**.

> **Important:** this repository contains a historical engineering implementation. The underlying heat-transfer formulation is useful for study and preliminary analysis, but the current VBA source contains several implementation details that should be verified before research-grade or design use. These are documented explicitly in [Known implementation verification points](#known-implementation-verification-points).

## Overview

Heat transported through a buried district-heating pipe is continuously transferred from the water to the surrounding soil. The resulting fluid-temperature decrease depends on:

- inlet water temperature;
- undisturbed soil temperature;
- mass-flow rate;
- pipe length;
- burial depth;
- carrier-pipe diameter;
- insulation thickness and conductivity;
- casing geometry;
- soil thermal conductivity;
- internal convective heat transfer;
- water thermophysical properties.

The principal VBA function, <code>Tout</code>, represents the thermal path as a series of resistances from the flowing water to the surrounding soil and then applies a steady-state axial energy balance to estimate the outlet temperature.

A simplified function, <code>Tout_simple</code>, embeds a historical LOGSTOR steel-pipe catalogue and several fixed assumptions so that the calculation can be called using only inlet temperature, mass flow, pipe length, and nominal diameter.

The repository also includes:

- <code>XSteam.vba</code> for water and steam properties;
- <code>f_Clamond.vba</code> for the Darcy-Weisbach friction factor;
- <code>zOthers.vba</code> for helper functions such as Reynolds number and π;
- an example macro-enabled Excel workbook.

## Repository structure

~~~text
.
├── TemperatureDrop_Buried&InsulatedPipeV02_r02.xlsm
├── Tout.vba
├── Tout_simple.vba
├── XSteam.vba
├── f_Clamond.vba
├── zOthers.vba
├── LICENSE
└── README.md
~~~

## Thermal model

### Overall temperature-decay formulation

For steady flow through a pipe segment, the implemented outlet-temperature relationship is:

$$T_{out}=T_{soil}+\left(T_{in}-T_{soil}\right)\exp\left[-\frac{1}{R_{tot}\dot{m}c_p}\right]$$

where:

- **T<sub>in</sub>** = inlet water temperature [°C]
- **T<sub>out</sub>** = outlet water temperature [°C]
- **T<sub>soil</sub>** = undisturbed soil temperature [°C]
- **ṁ** = water mass-flow rate [kg/s]
- **c<sub>p</sub>** = water specific heat capacity [J/(kg·K)]
- **R<sub>tot</sub>** = total thermal resistance of the complete pipe segment [K/W]

The temperature drop is:

$$\Delta T=T_{in}-T_{out}$$

Because the thermal resistances in the current formulation are calculated for the full pipe length **L**, the exponent is dimensionless.

### Total thermal resistance

The implemented thermal resistance network is conceptually:

$$R_{tot}=R_f+R_p+R_i+R_c+R_s$$

where:

- **R<sub>f</sub>** = internal convection resistance;
- **R<sub>p</sub>** = steel carrier-pipe conduction resistance;
- **R<sub>i</sub>** = insulation conduction resistance;
- **R<sub>c</sub>** = outer casing conduction resistance;
- **R<sub>s</sub>** = soil conduction resistance.

This is a steady-state radial heat-transfer model for a **single buried pipe**.

## Cylindrical conduction resistances

For a cylindrical layer with inner diameter D<sub>in</sub>, outer diameter D<sub>out</sub>, thermal conductivity k, and pipe length L:

$$R=\frac{\ln\left(D_{out}/D_{in}\right)}{2\pi Lk}$$

The VBA implementation applies this expression to the steel pipe, insulation, and outer casing.

Accordingly:

$$R_p=\frac{\ln\left(D_2/D_1\right)}{2\pi Lk_p}$$

$$R_i=\frac{\ln\left(D_3/D_2\right)}{2\pi Lk_i}$$

$$R_c=\frac{\ln\left(D_4/D_3\right)}{2\pi Lk_c}$$

The current source uses fixed thermal-conductivity values:

| Layer | VBA symbol | Current value |
|---|---|---:|
| Steel pipe | <code>TCp</code> | 51 W/(m·K) |
| Insulation | <code>TCi</code> | 0.027 W/(m·K) |
| Outer casing | <code>TCc</code> | 0.43 W/(m·K) |
| Soil | <code>TCs</code> | 1.6 W/(m·K) |

These are model assumptions, not universal material values. For engineering studies they should be replaced or verified against the actual pipe system, insulation ageing state, moisture conditions, and soil properties.

## Soil thermal resistance

For the buried cylindrical pipe representation used in the code:

$$R_s=\frac{\ln\left[\frac{z}{r_o}+\sqrt{\left(\frac{z}{r_o}\right)^2-1}\right]}{2\pi Lk_s}$$

where:

- **z** = burial depth to the pipe centreline;
- **r<sub>o</sub>** = outer pipe/casing radius;
- **k<sub>s</sub>** = soil thermal conductivity.

The logarithmic term is equivalent to an inverse-hyperbolic-cosine form.

This type of buried-pipe conduction treatment is consistent with classical analytical approaches for underground heat-distribution systems, where pipe geometry, soil conductivity, burial depth, and boundary conditions determine the external thermal resistance [1].

## Internal convection

The internal convective resistance is conceptually:

$$R_f=\frac{1}{h_fA_f}$$

with:

$$A_f=\pi D_1L$$

and:

$$h_f=\frac{Nu\,k_w}{D_1}$$

where:

- **h<sub>f</sub>** = internal convective heat-transfer coefficient [W/(m²·K)];
- **A<sub>f</sub>** = internal wetted surface area [m²];
- **Nu** = Nusselt number;
- **k<sub>w</sub>** = water thermal conductivity [W/(m·K)];
- **D<sub>1</sub>** = inner carrier-pipe diameter [m].

The VBA source uses a Gnielinski-type turbulent internal-flow correlation:

$$Nu=\frac{(f/8)(Re-1000)Pr}{1+12.7\sqrt{f/8}\left(Pr^{2/3}-1\right)}$$

where **f** is the Darcy friction factor, **Re** is the Reynolds number, and **Pr** is the Prandtl number [2].

## Reynolds number

The helper function <code>Reynolds</code> calculates:

$$Re=\frac{4\dot{m}}{\pi D\mu}$$

where **μ** is the dynamic viscosity.

In the current helper function:

- mass flow is in kg/s;
- diameter is expected in mm and is internally converted to metres;
- viscosity is obtained from <code>XSteam.vba</code>.

## Darcy-Weisbach friction factor

The repository includes <code>f_Clamond.vba</code>, which evaluates the Darcy-Weisbach friction factor using **Didier Clamond's numerical algorithm for the Colebrook equation**.

The Colebrook equation is:

$$\frac{1}{\sqrt{f}}=-2\log_{10}\left(\frac{\varepsilon/D}{3.7}+\frac{2.51}{Re\sqrt{f}}\right)$$

The numerical algorithm is the work of **Didier Clamond**, not an original algorithm of this repository [3].

The included VBA implementation was adapted for this tool from Clamond's published/available implementation.

## Water properties

The repository includes <code>XSteam.vba</code>, based on **Magnus Holmgren's XSteam** implementation of IAPWS-IF97 water and steam properties [4].

The current temperature-drop functions use XSteam-derived quantities including:

- density;
- specific heat capacity;
- dynamic viscosity.

Water thermal conductivity is represented separately in the VBA source by a temperature-dependent polynomial.

### Third-party attribution

Two important numerical components are therefore external scientific/software contributions:

- **XSteam**: Magnus Holmgren;
- **Clamond Colebrook solver**: Didier Clamond.

Their original authorship should be preserved when this repository or derivative work is reused.

## Main VBA function: <code>Tout</code>

The full function is called as:

~~~text
Tout(Tin, Tsoil, mFlow, L, z, P, eps, D1, D2, D3, D4)
~~~

### Inputs

| Input | Meaning | Current code convention |
|---|---|---|
| <code>Tin</code> | Inlet water temperature | °C |
| <code>Tsoil</code> | Undisturbed soil temperature | °C |
| <code>mFlow</code> | Water mass-flow rate | kg/s |
| <code>L</code> | Pipe length | m |
| <code>z</code> | Burial depth | same length unit as D4; current examples use mm |
| <code>P</code> | Water static pressure | bar |
| <code>eps</code> | Absolute roughness | same length unit as D1 |
| <code>D1</code> | Carrier-pipe inner diameter | current Reynolds helper expects mm |
| <code>D2</code> | Carrier-pipe outer diameter | normally mm in current workbook/source |
| <code>D3</code> | Insulation outer diameter | normally mm |
| <code>D4</code> | Outer casing diameter | normally mm |

### Output

The function returns the estimated outlet water temperature in °C.

## Simplified function: <code>Tout_simple</code>

The simplified function is called as:

~~~text
Tout_simple(Tin, mFlow, L, DN)
~~~

It internally assumes:

- undisturbed soil temperature = 10 °C;
- burial depth = 1000 mm;
- water pressure = 8 bar;
- historical LOGSTOR steel/insulation geometry;
- fixed material thermal conductivities.

Inputs are:

| Input | Meaning | Unit |
|---|---|---|
| <code>Tin</code> | Inlet water temperature | °C |
| <code>mFlow</code> | Mass-flow rate | kg/s |
| <code>L</code> | Pipe length | m |
| <code>DN</code> | Nominal pipe size | catalogue DN |

This function is convenient for demonstration and rapid screening, but embedded catalogue values should be verified against current manufacturer data before engineering use.

## Example workbook

The macro-enabled workbook:

**TemperatureDrop_Buried&InsulatedPipeV02_r02.xlsm**

demonstrates how the VBA functions can be called directly from Excel.

The VBA modules can also be imported into another macro-enabled workbook.

Typical workflow:

1. Download or clone the repository.
2. Open the <code>.xlsm</code> workbook in Microsoft Excel.
3. Enable macros if the file is trusted and your security policy permits it.
4. Inspect the VBA modules before use.
5. Enter the thermal, hydraulic, and geometric inputs.
6. Call <code>Tout</code> or <code>Tout_simple</code> from an Excel cell or another VBA procedure.
7. Verify units and assumptions before interpreting results.

## Known implementation verification points

The current source is retained as a transparent historical engineering tool. During the present repository review, the following points were identified directly from the VBA files.

### 1. Reynolds number is not assigned to <code>Re</code> before the Nusselt calculation

Both <code>Tout.vba</code> and <code>Tout_simple.vba</code> calculate the friction factor using:

~~~text
f = f_Clamond(Reynolds(...), ...)
~~~

but the subsequent Nusselt expression uses:

~~~text
(Re - 1000)
~~~

without first assigning:

~~~text
Re = Reynolds(...)
~~~

If <code>Option Explicit</code> is not active, VBA can treat an undeclared variable as a Variant/Empty value. The current source should therefore be corrected and validated before the convective heat-transfer result is relied upon.

### 2. Internal wetted-area unit conversion should be checked

The Reynolds helper explicitly treats D1 as millimetres and converts it to metres.

The heat-transfer coefficient calculation similarly uses:

~~~text
D1 / 1000
~~~

However, the wetted-area expression currently uses:

~~~text
Af = PiNumber() * D1 * L
~~~

without the corresponding millimetre-to-metre conversion.

For SI-consistent area calculation, D1 should be expressed in metres.

### 3. <code>Tout_simple</code> DN250 casing diameter should be verified

The embedded outer-casing array contains the sequence:

~~~text
..., 315, 40, 450, ...
~~~

at the DN250 location.

This value should be checked against the intended historical LOGSTOR catalogue before the DN250 simplified calculation is used.

### 4. Catalogue data are historical

The embedded LOGSTOR dimensions and assumed thermal conductivities may not represent current products.

For contemporary design calculations, use current manufacturer data.

### 5. No explicit validity checks are implemented for the complete heat-transfer model

The current functions do not systematically validate:

- mass-flow direction or zero flow;
- burial-depth geometry;
- Gnielinski-correlation applicability;
- Prandtl-number range;
- material-property range;
- temperature limits;
- dimensional consistency.

These should be addressed before using the tool as a design-grade calculator.

## Model assumptions

The current model assumes:

- steady-state heat transfer;
- one buried single pipe;
- constant undisturbed soil temperature;
- homogeneous soil thermal conductivity;
- constant material conductivities along the pipe;
- no longitudinal conduction in the pipe wall or soil;
- no explicit groundwater advection;
- no transient thermal storage in soil, insulation, casing, or steel;
- no interaction between parallel supply and return pipes;
- no thermal bridges at joints, valves, branches, or fittings;
- no ageing or moisture-dependent insulation model;
- water properties evaluated from the implemented property functions.

These assumptions are appropriate for a simplified analytical screening model, but not for every district-heating design problem.

## Supply and return pipes

The model evaluates one pipe at a time.

In a conventional district-heating network, supply and return pipes may be buried close together. Their thermal fields can interact, particularly in twin-pipe systems or closely spaced single-pipe installations.

Such pipe-to-pipe thermal interaction is **not represented explicitly** in the present formulation.

For network heat-loss studies requiring coupled supply/return behaviour, a thermal-resistance model specifically derived for the installed pipe arrangement should be used.

## Steady state versus transient operation

The current formulation is steady state.

It does not reproduce:

- start-up;
- shutdown;
- changing flow rates within the pipe residence time;
- propagation of temperature fronts;
- time-dependent soil temperature fields;
- thermal inertia of pipe materials;
- short-term storage effects in the water column.

For hourly or sub-hourly district-heating network simulation, a transient pipe model may be more appropriate.

## Applications

With appropriate verification, the underlying methodology can support:

- preliminary district-heating pipe heat-loss estimation;
- buried hot-water pipe temperature-drop calculations;
- sensitivity analysis for insulation thickness;
- sensitivity analysis for soil conductivity;
- comparison of pipe diameters;
- influence of mass flow on outlet temperature;
- district-heating teaching exercises;
- Excel-based engineering demonstrations;
- screening of thermal distribution losses.

## Recommended engineering workflow

For research or engineering use:

1. verify all pipe dimensions against the actual product;
2. use consistent SI units internally;
3. verify water properties over the intended operating range;
4. correct and validate the Reynolds/Nusselt implementation;
5. verify the internal convective area calculation;
6. check the validity range of the selected Nusselt correlation;
7. use project-specific insulation and soil thermal conductivities;
8. compare results with manufacturer heat-loss data or another validated model;
9. perform sensitivity analysis for soil temperature, burial depth, mass flow, and insulation;
10. document the code version and all assumptions.

## License

The repository-specific source is distributed under the **MIT License**, as stated in the repository <code>LICENSE</code> file.

The repository also contains third-party material, including XSteam-derived code and a VBA adaptation of Clamond's algorithm. Their original authorship and source notices should be preserved.

## Citation

The original archived software release is available through Zenodo:

**Tol, H. İ. (2019). _DrTol/temperature_drop-Excel: First release_ (v01.r00). Zenodo.**  
DOI: https://doi.org/10.5281/zenodo.2550093

The current GitHub repository is:

**Tol, H. İ. _Steady-State Temperature Drop in Buried District Heating Pipes using Excel/VBA_.**  
GitHub: https://github.com/DrTol/dh-buried-pipe-temperature-drop

When scientific work relies materially on the third-party numerical components, cite their original sources as well.

## References

**[1] Kusuda, T. (1981).** *Heat Transfer Analysis of Underground Heat and Chilled-Water Distribution Systems.* NBSIR 81-2378, National Bureau of Standards, U.S. Department of Commerce.  
DOI: https://doi.org/10.6028/NBS.IR.81-2378

**[2] Gnielinski, V. (1976).** New Equations for Heat and Mass Transfer in Turbulent Pipe and Channel Flow. *International Chemical Engineering, 16*(2), 359–368.

**[3] Clamond, D. (2009).** Efficient Resolution of the Colebrook Equation. *Industrial & Engineering Chemistry Research, 48*(7), 3665–3671.  
DOI: https://doi.org/10.1021/ie801626g

**[4] Holmgren, M.** *X Steam, Thermodynamic Properties of Water and Steam.* MATLAB Central File Exchange. Based on IAPWS-IF97.  
https://www.mathworks.com/matlabcentral/fileexchange/9817-x-steam-thermodynamic-properties-of-water-and-steam

Additional background references in the original implementation include standard heat-transfer texts and historical resources on buried insulated piping.

## Acknowledgements

Above all, I give thanks to **Allah, The Creator (C.C.)**, and honor His name **Al-‘Alīm (The All-Knowing)**.

This repository is dedicated to the memory of my father, **Bekir Tol**.

I also acknowledge the open-source scientific and engineering community whose shared software and technical discussions supported the development of this tool.

Special acknowledgement is due to:

- **Magnus Holmgren** for XSteam;
- **Didier Clamond** for the efficient Colebrook-equation solution algorithm.

---

**Keywords:** district heating pipe heat loss, buried district heating pipe, pipe temperature drop, insulated pipe heat loss, pre-insulated steel pipe, district heating Excel, district heating VBA, buried pipe thermal resistance, outlet temperature calculation, hot water pipe heat loss, district heating network heat loss, soil thermal resistance, thermal distribution losses, Excel heat transfer calculator, VBA engineering tool, Gnielinski correlation, Colebrook friction factor, Clamond algorithm, XSteam, steady-state pipe heat transfer.

# DoseToVolume

An Eclipse Scripting API (ESAPI) plugin for Varian Eclipse **v15** that reports the dose to an absolute volume, **D(x cc)**, for one or many structures and one or many volumes at once, read directly from the cumulative DVH. Results are shown in **cGy** and can be pasted straight into Excel.

Typical use: checking small-volume OAR constraints such as D0.03cc, D0.035cc

> **Disclaimer:** This software is provided for research and educational use and is not a medical device. It has not been cleared or approved by any regulatory body. Verify every result against Eclipse's own DVH statistics and your local clinical procedures before relying on it for any clinical decision. See [Validation status](#validation-status) and the [license](LICENSE).

## Features

- Runs from the **External Beam Planning** workspace on the open plan (or the first plan sum in scope if no plan is open)
- **Multi-structure:** checkbox list of all non-empty structures, with a filter box and a "Select shown" button
- **Multi-volume:** enter several volumes at once, e.g. `0.03, 0.035, 1, 2`
- Output table: structure volume, Dmax, and one D(x cc) column per volume, all in **cGy**
- **Copy table** button puts a tab-separated table on the clipboard for Excel
- **Read-only:** the script never modifies the patient, plan or structure set (`IsWriteable = false`)
- Clear messages instead of silent failures (no dose calculated, volume larger than the structure, no usable DVH)

## How it works

1. For each selected structure, one cumulative DVH is requested with `GetDVHCumulativeData` using absolute dose, absolute volume (cm³) and a 0.001 Gy bin width.
2. For each requested volume, the script finds where the cumulative curve crosses that volume and **linearly interpolates** between the two neighbouring DVH points.
3. Edge cases:
   - Volume larger than the structure: shown as `n/a (> vol)`.
   - Volume equal to or covering the whole structure: the minimum dose is returned.
   - Volume smaller than the DVH can resolve at Dmax: the maximum dose is returned.
4. Doses are converted to cGy whether the DVH is returned in Gy or cGy.

## Requirements

- Varian Eclipse **v15** with the Eclipse Scripting API (ESAPI) licensed and enabled at your site
- Visual Studio (any version that can build .NET Framework 4.5 class libraries)
- A calculated dose on the plan you open

The code is written in C# 5-compatible syntax (no string interpolation, no `?.` operator).

## Build

1. Create a new **Class Library (.NET Framework 4.5)** project, platform **x64**.
2. Add `DoseAtVolume.cs` to the project.
3. Add references:
   - `VMS.TPS.Common.Model.API.dll` and `VMS.TPS.Common.Model.Types.dll` from your Eclipse installation's ESAPI folder
   - `PresentationCore`, `PresentationFramework`, `WindowsBase`, `System.Xaml`
4. Build. The output DLL is the binary plugin.

> **Do not commit the Varian DLLs to this repository.** They are proprietary. Reference them from your own Eclipse installation, and keep `*.dll` in `.gitignore`.

## Install and run

1. Copy the built DLL to your site's ESAPI scripts location.
2. Approve and register the plugin following your department's Eclipse script approval procedure (this varies by site and Eclipse version).
3. Open a patient and plan in the **External Beam Planning** workspace and run the script from the scripts menu.

## Usage

1. Tick one or more structures (use the filter box to narrow a long list).
2. Enter the volumes in cc, separated by commas or spaces. Use `.` as the decimal point.
3. Click **Calculate** (or press Enter in the volume box).
4. Read the table, or click **Copy table** and paste it into Excel.

Example output:

| Structure   | Volume (cc) | Dmax (cGy) | D0.03cc (cGy) | D0.035cc (cGy) | D1cc (cGy) | D2cc (cGy) |
|-------------|-------------|------------|---------------|----------------|------------|------------|
| BrainStem   | 24.07       | 5421.0     | 5340.2        | 5310.4         | 5023.6     | 4791.5     |
| OpticChiasm | 0.92        | 5038.4     | 5012.1        | 4987.0         | n/a (> vol)| n/a (> vol)|

The values above are illustrative, not from a real patient.

## Limitations

- **Small volumes depend on grid resolution.** 0.035 cc is only about two voxels on a 2.5 mm dose grid, so results depend on the dose grid size and on how the structure is sampled. Values can differ slightly from the Eclipse DVH window or from `PlanningItem.GetDoseAtVolume`.
- Only non-empty structures are listed.
- Plan sums are supported only as a fallback when no single plan is open.
- Tested only against Eclipse v15 behavior; other versions may need changes.

## Validation status

This repository does not include clinical validation. Before clinical use, compare results against Eclipse's own DVH statistics for a set of test structures and volumes, document the comparison, and follow your institution's software commissioning and change-control process.

## Contributing

Issues and pull requests are welcome. Please do not include patient data, screenshots containing patient identifiers, or Varian binaries in issues or pull requests.

## License

Released under the [MIT License](LICENSE).

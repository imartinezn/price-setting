# Price-setting technologies in EU electricity markets

## 1. Introduction

This repository contains the code behind the manuscript "*Price-setting tipping points in decarbonising EU electricity markets*" (Martínez et al., in preparation), an open source framework for reverse-engineering price-setting technologies based on observed generation, cross-border flows, wholesale prices, and commodity costs.

This framework is used to assess a decade of hourly data across EU bidding zones and capture technological marginality across the full generation spectrum, from variable renewables (VRE, i.e. solar and wind power) and hydropower to nuclear and fossil-powered units.

The gained empirical insights can inform energy policy across multiple domains: clarifying the coupling of electricity prices and fossil fuel costs, quantifying the effect of increased VRE generation in displacing fossil fuel price-setters, and illustrating how interconnections affect price-setting.

## 2. Logic of the algorithm

Below, a schematic diagram of the logic of the price-setting identifying algorithm is displayed.

# <img src="./diagram/FigSupplA.png" align="right" />


## 3. Repository contents

This price-setting framework comprises one executable Python script, under the control of an Excel-based "control file" and several Excel data input files to support the reading of the user's commodity and price, generation, flows, loads and reservoir level data.
The repository contains the following files:

* *Price\_setting\_publishable.py* (the actual code)
* *control\_file.xlsx* (the control file, providing crucial input parameters to the code)
* *user\_commodity\_file.xlsx* (providing commodity time series to the code)
* *example\_inputs.xlsx* (templates for collecting generation and flow time series, to be provided to the code)

The most recent version of the algorithm was written for Python 3.13.

The [env](https://github.com/imartinezn/price-setting/tree/main/env) folder contains a .yml configuration file to install the needed packages to run the code.


## 4. Data and demonstration run

Input data series from external providers used in the paper are:

* The ENTSO-E time series of generation, flows, load, and reservoir filling levels per bidding zone can be obtained from https://transparency.entsoe.eu/. These can be re-used under CC-BY 4.0 license ([link](https://transparencyplatform.zendesk.com/hc/en-us/articles/40921911218961-Legal-Terms-and-Conditions)).
* The ENTSO-E time series of day-ahead price data, which any user can download but which can NOT be re-distributed under CC-BY 4.0 license (Art. 12.1.d EU REG 543/2013),
* The PLATTS data on commodity prices, which are not open.

We provide "dummy" data on [this Zenodo repository](https://zenodo.org/records/24625875) to allow a demonstration run of the code.
The repository contains:

* A pre-filled *control\_file.xlsx* (cf. tabs "config" and "paths"),
* Actual time series of the ENTSO-E generation, flows, load, and reservoir filling data, here re-used under CC-BY 4.0 license,
* A fabricated (but somewhat realistic) time series of the day-ahead price data (*PRICES\_TIME\_SERIES\_dummy.csv*),
* A fabricated (but somewhat realistic) time series of the commodity price data (*user\_commodity\_file\_dummy.xlsx*).

To perform a demonstration run, the user should do the following:

* Download all files on the [Zenodo](https://zenodo.org/records/24625875) repository, and place them in a local folder, along with the code *Price\_setting\_publishable.py* and the *environment.yml* file from the [env](https://github.com/imartinezn/price-setting/tree/main/env) folder.
* Insert these commands in an Anaconda Prompt or terminal:
``` bash
cd [path to the chosen folder]
conda install environment.yml
```
* Once installed, activate the environment:
``` bash
conda activate price_setting_env
```
* Once activated, execute the code:
``` bash
python price_setting_publishable.py
```

The demonstration run is pre-set to cover only one year of data (2015; tab "config"), which will take around 10 minutes to complete on a normal laptop computer.

The demonstration run will create a new folder named "output" in the parent directory, which will contain one file entitled "*results_7step_(...).csv*" for each bidding zone in the run (cf. tab "zones" in the control file), containing hourly time series of price-setting technologies plus various diagnostic parameters from the algorithm. (A few other intermediate and diagnostic files are also produced.)


## License

See also the [LICENSE](./LICENSE.md) file.

## Authors

Ignacio Martínez, Directorate-General for Energy, European Commission, ignacio.martinez1@ec.europa.eu

Derck Koolen, Directorate-General for Energy, European Commission \& School of Economics, Utrecht University, derck.koolen@ec.europa.eu

Massimo Tognoni, Directorate-General for Energy, European Commission, massimo.tognoni@ec.europa.eu

Sebastian Sterl, Directorate-General for Energy, European Commission \& Faculty of Engineering, Vrije Universiteit Brussel (VUB), sebastian.sterl@vub.be


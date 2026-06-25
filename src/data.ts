import { Parameter } from "./types";

export const PARAMETERS: Parameter[] = [
  { id: "pre_heating_temp", name: "Pre heating temp of Pulp", unit: "C", min: 50, max: 70, target: 60 },
  { id: "pasteurization_temp", name: "Pasteurization Temp of Pulp", unit: "C", min: 104, max: 110, target: 107 },
  { id: "filling_temp", name: "Filling Temp of Pulp", unit: "C", min: 15, max: 35, target: 30 },
  { id: "net_weight", name: "Net wt of pulp in drum", unit: "Kg", min: 223, max: 224, target: 223 },
  { id: "brix_of_pulp", name: "Brix of Pulp", unit: "Degree", min: 21.7, max: 22.5, target: 21.7 },
  { id: "acidity", name: "Acidity", unit: "%", min: 0.5, max: 1.1, target: 0.6 },
  { id: "consistency", name: "Consistency", unit: "cm / 30sec", min: 0, max: 8, target: 8 },
  { id: "black_specks", name: "Black specks / 10 gm", unit: "Nos", min: 0, max: 5, target: 0 },
  { id: "brown_specks", name: "Brown specks / 10 gm", unit: "Nos", min: 0, max: 15, target: 0 },
  { id: "initial_brix", name: "Initial Brix", unit: "Degree", min: 13.5, max: 18, target: 14 },
  { id: "raw_mango_brix", name: "Raw mango Brix", unit: "Degree", min: 5.00, max: 12.00, target: 9.00 },
  { id: "l_value", name: "L value D65/10", unit: "value", min: 0, max: 100, target: 50 },
  { id: "a_value", name: "a value D65/10", unit: "value", min: 0, max: 25, target: 13 },
  { id: "b_value", name: "b value D65/10", unit: "value", min: 0, max: 40, target: 27 },
  { id: "flavour", name: "Flavour", unit: "-", min: 0, max: 0, target: "Typical Totapuri" },
  { id: "colour", name: "Colour", unit: "-", min: 0, max: 0, target: "Golden Yellow" },
  { id: "taste", name: "Taste", unit: "-", min: 0, max: 0, target: "Natural Totapuri" }
];

export const DEMO_EXCEL_DATA = `Hour\tParameter\tResult\tRemark
01:00\tPre heating temp of Pulp\t60.5\tStable
01:00\tPulp Pasteurization Temp\t108.8\tOptimal Pasteurization
01:00\tFilling Temp of Pulp\t28.5\tWithin limits
01:00\tNet wt\t223.8\tDrum #42
01:00\tBrix\t22.1\tHigh Brix Totapuri
01:00\tAcidity (%)\t0.75\tNice acidity balance
01:00\tConsistency\t6.5\tStandard
01:00\tBlack specks\t1\tNegligible
01:00\tBrown specks\t2\tVery low
01:00\tL value\t52.4\tExcellent colour profile
01:00\ta value\t12.8\tNatural shade
01:00\tb value\t28.2\tDeep yellow
01:00\tFlavour\tTypical Totapuri\tPure aroma
01:00\tColour\tGolden Yellow\tRich tint
01:00\tTaste\tNatural Totapuri\tSweet & tangy

02:00\tPre heating temp of Pulp\t61.2\tGood temp
02:00\tPulp Pasteurization Temp\t107.9\tStable
02:00\tFilling Temp of Pulp\t29.1\tNormal
02:00\tNet wt\t223.4\tDrum #43
02:00\tBrix\t21.9\tExcellent
02:00\tAcidity (%)\t0.68\tOptimal acidity
02:00\tConsistency\t7.0\tThick pulp
02:00\tBlack specks\t0\tPerfect Specks
02:00\tBrown specks\t3\tVery low
02:00\tL value\t51.8\tNice shade
02:00\ta value\t13.2\tWarm tint
02:00\tb value\t27.6\tGood golden
02:00\tFlavour\tTypical Totapuri\tSweet aroma
02:00\tColour\tGolden Yellow\tRich shade
02:00\tTaste\tNatural Totapuri\tStandard taste

03:00\tPre heating temp of Pulp\t59.8\tSlightly low
03:00\tPulp Pasteurization Temp\t108.2\tStable pasteurization
03:00\tFilling Temp of Pulp\t30.2\tWithin limits
03:00\tNet wt\t224.0\tDrum #44
03:00\tBrix\t22.0\tConsistent brix
03:00\tAcidity (%)\t0.71\tGood acidity
03:00\tConsistency\t6.8\tSteady viscosity
03:00\tBlack specks\t1\tNegligible specks
03:00\tBrown specks\t2\tAcceptable specks
03:00\tL value\t52.1\tExcellent tint
03:00\ta value\t12.9\tPerfect shade
03:00\tb value\t28.0\tRich color
03:00\tFlavour\tTypical Totapuri\tAromatic
03:00\tColour\tGolden Yellow\tVibrant yellow
03:00\tTaste\tNatural Totapuri\tStandard tangy
`;

export const RUBRIC_TEMPLATE_CSV = `Parameter,Result,Remark
Pre heating temp of Pulp,62.0,Good starting temp
Pasteurization Temp of Pulp,108.5,Stable
Filling Temp of Pulp,29.0,Normal
Net wt of pulp in drum,223.5,Standard Drum
Brix of Pulp,21.8,Excellent
Acidity,0.65,Normal Range
Consistency,6.0,Steady
Black specks / 10 gm,1,Acceptable
Brown specks / 10 gm,4,Acceptable
Initial Brix,14.5,Fresh batch
Raw mango Brix,9.2,Standard raw
L value D65/10,51.0,Vibrant
a value D65/10,13.5,Perfect hue
b value D65/10,27.5,Warm tone
Flavour,Typical Totapuri,Consistent flavor
Colour,Golden Yellow,Standard color
Taste,Natural Totapuri,Very sweet
`;

# Dynamic Monthly Budgeting Forecasting Model in Excel
By combining native statistical forecasting functions with dynamic array handling and logic-driven scenario controls, this model enables real-time sensitivity analysis across best-case, base-case, and worst-case financial outcomes.

![Mona]( https://github.com/aleriudoms-11/Dynamic-Monthly-Budgeting-Forecasting-Model-in-Excel/blob/main/0image.png)


## Overview
This repository contains the complete specification, architecture, and step-by-step documentation for a Dynamic Monthly Budgeting and Forecasting Model built in Microsoft Excel. The model establishes a continuous bridge between historical actual operating expenses, statistical multi-scenario forecasting, unit economics drivers, and a dynamically consolidated Profit and Loss (P&L) statement.


## Tech Stack:
Microsoft Excel (Data Building, Analysis, Graphics)
Microsoft Word (Project Script and documentation)
Microsoft Copilot (Images and Troubleshooting)
Windows Paint (Photo Editing)


## Excel Tech Bonus tips:

![Mona]( https://github.com/aleriudoms-11/Dynamic-Monthly-Budgeting-Forecasting-Model-in-Excel/blob/main/10image.png)
 

![Mona]( https://github.com/aleriudoms-11/Dynamic-Monthly-Budgeting-Forecasting-Model-in-Excel/blob/main/1image.png)
 

![Mona]( https://github.com/aleriudoms-11/Dynamic-Monthly-Budgeting-Forecasting-Model-in-Excel/blob/main/2image.png)
 

![Mona]( https://github.com/aleriudoms-11/Dynamic-Monthly-Budgeting-Forecasting-Model-in-Excel/blob/main/3image.png)

**Grab the final Excel file here:**

[https://github.com/aleriudoms-11/Dynamic-Monthly-Budgeting-Forecasting-Model-in-Excel/blob/main/Dynamic-Monthly-Budgeting-Forecasting-Model.xlsx](https://github.com/aleriudoms-11/Dynamic-Monthly-Budgeting-Forecasting-Model-in-Excel/blob/main/Dynamic-Monthly-Budgeting-Forecasting-Model.xlsx)
 

1. Let’s get started with our first tab: “Actual Expenses”. This tab shows the actual operating expenses for each department:

![Mona]( https://github.com/aleriudoms-11/Dynamic-Monthly-Budgeting-Forecasting-Model-in-Excel/blob/main/11image.png)
 
![Mona]( https://github.com/aleriudoms-11/Dynamic-Monthly-Budgeting-Forecasting-Model-in-Excel/blob/main/12image.png)
 
![Mona]( https://github.com/aleriudoms-11/Dynamic-Monthly-Budgeting-Forecasting-Model-in-Excel/blob/main/13image.png)
 

2. We will forecast these expenses going forward using Excel’s forecasting tools. Let’s start with a “Forecast” tab:

![Mona]( https://github.com/aleriudoms-11/Dynamic-Monthly-Budgeting-Forecasting-Model-in-Excel/blob/main/14image.png)
 

We will use the same data for our historical figures:

![Mona]( https://github.com/aleriudoms-11/Dynamic-Monthly-Budgeting-Forecasting-Model-in-Excel/blob/main/15image.png)
 

3. We will create different scenarios for these forecasts, like “the best-case scenario” or “worst-case scenario”. Let’s start by applying the EDATE formula for one year:

![Mona]( https://github.com/aleriudoms-11/Dynamic-Monthly-Budgeting-Forecasting-Model-in-Excel/blob/main/16image.png)
 

![Mona]( https://github.com/aleriudoms-11/Dynamic-Monthly-Budgeting-Forecasting-Model-in-Excel/blob/main/4image.png)
 

![Mona]( https://github.com/aleriudoms-11/Dynamic-Monthly-Budgeting-Forecasting-Model-in-Excel/blob/main/17image.png)
 

![Mona]( https://github.com/aleriudoms-11/Dynamic-Monthly-Budgeting-Forecasting-Model-in-Excel/blob/main/18image.png)
 

![Mona]( https://github.com/aleriudoms-11/Dynamic-Monthly-Budgeting-Forecasting-Model-in-Excel/blob/main/19image.png)
 

![Mona]( https://github.com/aleriudoms-11/Dynamic-Monthly-Budgeting-Forecasting-Model-in-Excel/blob/main/20image.png)
 

![Mona]( https://github.com/aleriudoms-11/Dynamic-Monthly-Budgeting-Forecasting-Model-in-Excel/blob/main/5image.png)
 
So, we just did the BASE CASE. Now let’s work on the BEST-CASE scenario! We are going to assume a 30% increase:
Best case:

![Mona]( https://github.com/aleriudoms-11/Dynamic-Monthly-Budgeting-Forecasting-Model-in-Excel/blob/main/21image.png)
 
However, because our Marketing (Customer Acquisition costs) is tied to our Revenue, we have to fix our best-case scenario forecast so it actually reflects a Best Case Scenario!

![Mona]( https://github.com/aleriudoms-11/Dynamic-Monthly-Budgeting-Forecasting-Model-in-Excel/blob/main/42image.png)
 
Same thing for our Worst Case, instead of spending more on Marketing we can spend less:

![Mona]( https://github.com/aleriudoms-11/Dynamic-Monthly-Budgeting-Forecasting-Model-in-Excel/blob/main/43image.png)
 

![Mona]( https://github.com/aleriudoms-11/Dynamic-Monthly-Budgeting-Forecasting-Model-in-Excel/blob/main/22image.png)
 

Worst case (30% decrease):

![Mona]( https://github.com/aleriudoms-11/Dynamic-Monthly-Budgeting-Forecasting-Model-in-Excel/blob/main/23image.png)
 

![Mona]( https://github.com/aleriudoms-11/Dynamic-Monthly-Budgeting-Forecasting-Model-in-Excel/blob/main/24image.png)
 

I promised this would be a dynamic spreadsheet, so if you change the scenario, the whole data updates accordingly:

![Mona]( https://github.com/aleriudoms-11/Dynamic-Monthly-Budgeting-Forecasting-Model-in-Excel/blob/main/25image.png)
 

4 – And finally, we will build a full Profit & Loss Statement to see how our forecasts affect the company’s profitability:

![Mona]( https://github.com/aleriudoms-11/Dynamic-Monthly-Budgeting-Forecasting-Model-in-Excel/blob/main/6image.png)

 
![Mona]( https://github.com/aleriudoms-11/Dynamic-Monthly-Budgeting-Forecasting-Model-in-Excel/blob/main/26image.png)
 

![Mona]( https://github.com/aleriudoms-11/Dynamic-Monthly-Budgeting-Forecasting-Model-in-Excel/blob/main/7image.png)
 

Let’s start populating our operating expenses for the Income Statement:

![Mona]( https://github.com/aleriudoms-11/Dynamic-Monthly-Budgeting-Forecasting-Model-in-Excel/blob/main/27image.png)
 

Now it’s time to build a LIVE CASE Scenario, this is so we can flick through scenarios dynamically:

![Mona]( https://github.com/aleriudoms-11/Dynamic-Monthly-Budgeting-Forecasting-Model-in-Excel/blob/main/28image.png)
 

Delete the forecast part of the LIVE CASE scenario for now:

![Mona]( https://github.com/aleriudoms-11/Dynamic-Monthly-Budgeting-Forecasting-Model-in-Excel/blob/main/29image.png)
 

![Mona]( https://github.com/aleriudoms-11/Dynamic-Monthly-Budgeting-Forecasting-Model-in-Excel/blob/main/30image.png)
 

![Mona]( https://github.com/aleriudoms-11/Dynamic-Monthly-Budgeting-Forecasting-Model-in-Excel/blob/main/31image.png)
 

![Mona]( https://github.com/aleriudoms-11/Dynamic-Monthly-Budgeting-Forecasting-Model-in-Excel/blob/main/32image.png)

Here we are using SUMIFS to add all Marketing expenses from the LIVE Scenario in the “Forecast” tab:
 

![Mona]( https://github.com/aleriudoms-11/Dynamic-Monthly-Budgeting-Forecasting-Model-in-Excel/blob/main/33image.png)
 

![Mona]( https://github.com/aleriudoms-11/Dynamic-Monthly-Budgeting-Forecasting-Model-in-Excel/blob/main/34image.png)
 

Because we built this spreadsheet fully dynamic, watch what happens when we change the scenario:

![Mona]( https://github.com/aleriudoms-11/Dynamic-Monthly-Budgeting-Forecasting-Model-in-Excel/blob/main/35image.png)
 

Let’s build the revenue line:

![Mona]( https://github.com/aleriudoms-11/Dynamic-Monthly-Budgeting-Forecasting-Model-in-Excel/blob/main/36image.png)
 
By first assuming the following:

![Mona]( https://github.com/aleriudoms-11/Dynamic-Monthly-Budgeting-Forecasting-Model-in-Excel/blob/main/8image.png) 

Now let’s link our Assumptions Section with the Top Revenue line in our Forecast:

![Mona]( https://github.com/aleriudoms-11/Dynamic-Monthly-Budgeting-Forecasting-Model-in-Excel/blob/main/37image.png)
 
And for COGS % of Revenue at 30% x Revenue, we link it to the top section for COGS:

![Mona]( https://github.com/aleriudoms-11/Dynamic-Monthly-Budgeting-Forecasting-Model-in-Excel/blob/main/38image.png)
 
![Mona]( https://github.com/aleriudoms-11/Dynamic-Monthly-Budgeting-Forecasting-Model-in-Excel/blob/main/9image.png)
 

> Assumed Tax Rate = 25%
> Taxes = Pre-tax Income x Pre-tax Income
> Net Income = Pre-tax Income - Taxes
> And now we have the full dynamic P&L that automatically updates depending on the preferred / likely scenarios:

### 3 - WORST CASE
![Mona](https://github.com/aleriudoms-11/Dynamic-Monthly-Budgeting-Forecasting-Model-in-Excel/blob/main/39image.png)
 

### 2 – BASE CASE
![Mona]( https://github.com/aleriudoms-11/Dynamic-Monthly-Budgeting-Forecasting-Model-in-Excel/blob/main/40image.png)
 

### – BEST CASE
![Mona]( https://github.com/aleriudoms-11/Dynamic-Monthly-Budgeting-Forecasting-Model-in-Excel/blob/main/41image.png)
 

## One Bonus!

In the worst-case scenario, the company is losing money so should not pay taxes. We can fix that with an IF statement:

![Mona]( https://github.com/aleriudoms-11/Dynamic-Monthly-Budgeting-Forecasting-Model-in-Excel/blob/main/44image.png)
 

THANK YOU GUYS

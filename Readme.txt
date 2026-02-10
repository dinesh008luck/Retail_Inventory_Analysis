Retail Performance & Inventory Analysis – README

Project Overview

This project analyses retail inventory, sales, and shipment data to evaluate inventory efficiency, identify demand–supply gaps, and recommend actions to improve sell-through and working capital utilisation. The focus is on translating data insights into practical merchandising and inventory planning decisions.


Business Objectives

* Assess alignment between stock levels, shipments, and sales
* Identify dead and slow-moving inventory
* Evaluate store-level allocation effectiveness
* Highlight high-performing categories and revenue growth opportunities
* Recommend process improvements for inventory planning


Data Used

Four core datasets were analysed:

Opening Stock.xlsx
Closing Stock.xlsx
Sales.xlsx
Stock Transfer Data.xlsx


Common keys across datasets:

Store
Region
Brand Code
Gender
Category
Broad Category
Reference Code
Product Code


Analytical Approach

Python (Pandas, NumPy) used for:
	Data cleaning and validation
	Aggregation and metric computation
	Allocation and attribute-level analysis

Excel used for:
	Structured data modelling and calculations
	Pivot analysis and summary dashboard

SQL used for:
	Data loading, validation, and aggregation

Power BI used for:
	Star-schema data modelling
	Measures and interactive dashboards

PowerPoint used for:
	Executive storytelling and business recommendations



Key Metrics

* Sales Quantity & Revenue
* Sell-Through %
* Days of Stock (DOS)
* Stock-to-Sales Ratio
* Dead Stock Flag


Key Insights

* Inventory levels significantly exceed sales velocity, leading to high Days of Stock
* Over 70% of stores are over-allocated relative to demand
* Several categories show minimal or zero sell-through despite high inventory
* A small number of categories consistently outperform and are under-scaled



Business Recommendations

* Liquidate and exit dead / slow-moving inventory
* Shift to demand-driven store replenishment
* Scale high sell-through categories instead of expanding assortment width
* Introduce attribute-level planning thresholds and auto-stop replenishment rules

---

 Tools Used

* Google colab
* Excel
* MS SQL
* Power BI
* PowerPoint



How to Use This Project (Google Colab)

	Open https://colab.research.google.com
	Upload and open the notebook:
		Retail_PerformanceV2.ipynb
	Upload all required input data files (Opening, Sales, Shipments, Closing).
 	Run all
	
	Download exported CSV files from the Colab Files panel.

Use outputs for:

	Excel analysis and dashboards
	Power BI data modelling and reports
	PowerPoint executive presentation

How to Use SQL
	Run CreateTable&LoadData.sql
	Create Table , stored procedure in sql & Load all raw datasets (Opening, Sales, Shipments, Closing) into the inventory database.
	Run aggregation and validation queries to:
	Use SQL Question Answer SQL_QA.sql file


Author

Dinesh Kumar

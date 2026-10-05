import os
import tomllib

from snowflake.core import Root
from snowflake.snowpark import Session

with open("./config.toml", "rb") as config_f:
    config = tomllib.load(config_f)

# print(config)  # careful: prints your password

session = Session.builder.configs(config["connections"]["myconnection"]).create()
root = Root(session)
#df = session.table("your_table_name").to_pandas()

# past two years + weight > 0
sql_stat_invoice = 'select * from PRD_EDW.FINAL_OUTPUT.FINAL_OUTPUT_INVOICELEVELDATABASE where "invoice_date" >= dateadd(year, -2, current_date()) and "weight" > 0;'
df = session.sql(sql_stat_invoice).to_pandas()

sql_stat_trade = 'select distinct "item_id", "trade_vs_processed" from PRD_EDW.FINAL_OUTPUT.FINAL_OUTPUT_SALESFORECASTDATA'
df_trade = session.sql(sql_stat_trade).to_pandas()
session.close()

#print(df.head())

# fields in common and on snowflake
col_on_snowflake = ["system", "item_id", "item_description", "merchandise_class", "product_class", "product_line", "species", "mfg_type", "meat_type", "price_uom", "purchase_uom", "forecast_group", "pack_type", "rm_product_class", "brand_description"]

#astra
astra_df = df.loc[df["system"] == "Astra", col_on_snowflake]

#aspen, empty for now from snowflake, for future logic
#aspen_df = df.loc[df["system"] == "Aspen", col_on_snowflake]

row_len = 10 #len(astra_df)
for i in range(0, row_len): 
    row = astra_df.iloc[i].to_dict()
    print(row["item_id"])

    trade = df_trade.loc[df_trade["item_id"] == row["item_id"], "trade_vs_processed"]
    print(trade)
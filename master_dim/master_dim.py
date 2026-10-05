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
sql_statement = 'select * from PRD_EDW.FINAL_OUTPUT.FINAL_OUTPUT_INVOICELEVELDATABASE where "invoice_date" >= dateadd(year, -2, current_date()) and "weight" > 0;'
df = session.sql(sql_statement).to_pandas()
session.close()

print(df.head())
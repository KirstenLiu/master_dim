import io
import re
import numpy
import pandas
import tomllib
from datetime import date
from pathlib import Path

#from pathmagic import File
from snowflake.core import Root
from snowflake.snowpark import Session

from office365.sharepoint.client_context import ClientContext
from office365.runtime.auth.authentication_context import AuthenticationContext

import logging

logging.basicConfig(
    level=logging.DEBUG, # Capture INFO, WARNING, ERROR, and CRITICAL
    format='%(asctime)s - %(levelname)s - %(message)s',
    datefmt='%Y-%m-%d %H:%M:%S',
    filename='master_dim.log', # Omit this to log straight to the console
    filemode='w'        # 'w' overwrites the file; 'a' appends (default)
)

EXCEL_FLAT_OUT = "./master_dim_output.xlsx"

#weekly price book, flat file for now, will use sharepoint link in future. file name like "Price Book Final Effective 10.25.2026 to 10.31.2026.xlsx"
PRICE_BOOK_DIR = Path(r"C:\Users\KirstenLiu\OneDrive - HV Randall Foods LLC\Desktop\kliu\proj\master_dimension")
PRICE_BOOK_GLOB = "Price Book Final Effective *.xlsx"
PRICE_BOOK_SHEET = "main"
PRICE_BOOK_COLS = ["New Price", "Old Price", "Difference", "Frequency"]


#Because some items now appear on several rows, item_id is no longer unique in the output. 
#Anything downstream that treats it as a key will need to use item_id + Customer instead.
def find_latest_price_book(folder: Path = PRICE_BOOK_DIR) -> Path:
    #pick the file with the latest effective start date in its name, not by file modified time
    pattern = re.compile(r"Effective (\d{1,2})\.(\d{1,2})\.(\d{4})")
    dated_files = []
    for f in folder.glob(PRICE_BOOK_GLOB):
        if f.name.startswith("~$"): #excel lock file while workbook is open
            continue
        m = pattern.search(f.name)
        if m:
            month, day, year = map(int, m.groups())
            dated_files.append((date(year, month, day), f))
        else:
            logging.warning("price book file name not in expected format: %s", f.name)

    if not dated_files:
        raise FileNotFoundError(f"no price book matching '{PRICE_BOOK_GLOB}' in {folder}")
    effective_date, latest = max(dated_files)
    logging.info("using price book %s effective %s", latest.name, effective_date)
    return latest

def read_price_book(path: Path, sheet_name: str = PRICE_BOOK_SHEET) -> pandas.DataFrame:
    try:
        df = pandas.read_excel(path, sheet_name=sheet_name, dtype={"Item #": str})
    except PermissionError as e:
        raise PermissionError(f"cannot read {path.name}, close it in Excel and rerun") from e

    #Selection #, Prc Level, Customer only filled on first row of each customer block
    df[["Selection #", "Prc Level", "Customer"]] = df[["Selection #", "Prc Level", "Customer"]].ffill()
    df["Item #"] = df["Item #"].str.strip()
    df = df.dropna(subset=["Item #"])
    df = df[df["Item #"] != ""]
    #avoid float noise like -0.2600000000000007 from the excel Difference formula
    df[["New Price", "Old Price", "Difference"]] = df[["New Price", "Old Price", "Difference"]].round(4)
    return df

def map_price_book(df_result: pandas.DataFrame, df_price: pandas.DataFrame) -> pandas.DataFrame:
    #same item can be priced for several customers, one output row per (item, customer)
    key_comb = ["Item #", "Customer"]
    price_per_customer = (
        df_price[ key_comb + PRICE_BOOK_COLS]
        .drop_duplicates()
        .rename(columns={"Item #": "item_id"})
    )
    #left join on df_result so item without price will be intact
    merged = df_result.merge(price_per_customer, on="item_id", how="left")

    matched = merged.loc[merged["Customer"].notna(), "item_id"].nunique()
    logging.info("price book mapped %d from price book of %d items into %d rows", matched, len(df_result), len(merged))
    print(f"price book mapped {matched} from price book of {len(df_result)} items into {len(merged)} rows")
    return merged

def cal_lean_point(item_desc: str) -> str:
    #item_desc = "testing: wejhr kjh 45/55 sweijot"
    pattern = r"\d{2}\/\d{2}"

    lean_point = ""
    positions = [match.start() for match in re.finditer(pattern, item_desc)]
    if len(positions) == 1:
        lean_point = item_desc[positions[0]:positions[0]+5]
        logging.debug(lean_point)
        front = int(lean_point[:2])
        rear = int(lean_point[3:])
        if front+rear == 100:
            logging.debug("front %d, rear %d in lean_point %s", front, rear, lean_point)
            return lean_point
    else:
        logging.debug(item_desc)
    return ""

'''def sharepoint_auth_read(relative_url: str) -> pandas.DataFrame:
        with open("./config_sharepoint.toml", "rb") as config_f:
                config = tomllib.load(config_f)
        sharepoint_url = config["excel.input"]["url"]
        
        ctx_auth = AuthenticationContext()
        ctx_auth.with_interactive(config["azure"]["tenant_id"], config["azure"]["client_id"])
        ctx = ClientContext(sharepoint_url, ctx_auth)
        web = ctx.web
        ctx.load(web)
        ctx.execute_query()
        #relative_url = "/sites/Snowflake/Shared Documents/Forms/Master Dimension.xlsx"
        response = File.open_binary(ctx, relative_url)

        bytes_file_obj = io.BytesIO()
        bytes_file_obj.write(response.content)
        bytes_file_obj.seek(0)

        df = pandas.read_excel(bytes_file_obj)
        return df'''

#def write_sharepoint():

if __name__ == "__main__":
    with open("./config_deploy.toml", "rb") as config_f:
        config = tomllib.load(config_f)

    session = Session.builder.configs(config["connections"]["myconnection"]).create()
    root = Root(session)
    #df = session.table("your_table_name").to_pandas()

    #fields in common and on snowflake
    col_on_snowflake = ["system", "item_id", "item_description", "merchandise_class", "product_class", "product_line", "species", "mfg_type", "meat_type", "price_uom", "purchase_uom", "forecast_group", "pack_type", "rm_product_class", "Bone", "brand_description", "product_category_description", "product_sub_category_description", "warehouse_id", "qty_ordered", "qty_delivered", "weight", "cases"]
    header = ["system", "item_id", "item_description", "merchandise_class", "product_class", "product_line", "species", "mfg_type", "meat_type", "price_uom", "purchase_uom", "forecast_group", "pack_type", "rm_product_class", "Bone", "brand_description"]

    partial_state = 'select "item_id", "system",'
    for col in col_on_snowflake:
        if col != "item_id" and col != "system":
            if col == "rm_product_class":
                #use nullif to turn blank into nulls, mode in sql return the most frequent value and rignore nulls
                line = '    mode(nullif(trim("'+col+'"), \'\'))            as "'+col+'",\n'
            elif col == "warehouse_id":
                line = '    mode(nullif(trim("'+col+'"), \'\'))            as "'+col+'",\n'
            else:
                line = '    listagg(distinct "'+col+'", '+"""', ')            as """+'"'+col+'",\n'
            partial_state = partial_state + line

    partial_state = partial_state[:-2] +"""\nfrom PRD_EDW.FINAL_OUTPUT.FINAL_OUTPUT_INVOICELEVELDATABASE
    where "invoice_date" >= dateadd(year, -1, current_date()) and "weight" > 0
    group by "item_id", "system"
    order by "item_id" desc"""

    #print(partial_state)

    # past two years + weight > 0 ##originally two years
    #sql_stat_invoice = 'select * from PRD_EDW.FINAL_OUTPUT.FINAL_OUTPUT_INVOICELEVELDATABASE where "invoice_date" >= dateadd(year, -2, current_date()) and "weight" > 0;'

    # change to  past one year +  weight > 0 on unique item_id on invoice
    sql_stat_invoice = partial_state
    df = session.sql(sql_stat_invoice).to_pandas()

    # Astra, only for backfill
    sql_stat_comcode_astra = """SELECT "itmiid", "itmit5", "itmdes", "itmtyp", "itmmgl" FROM SOURCES.SRC_ASTRA.SRC_ASTRA_ITMMAS WHERE "itmsts" = 'A'"""
    df_itmmas = session.sql(sql_stat_comcode_astra).to_pandas()
    
    #sql_stat_trade = 'select distinct "item_id", "trade_vs_processed" from PRD_EDW.FINAL_OUTPUT.FINAL_OUTPUT_SALESFORECASTDATA'
    #df_trade = session.sql(sql_stat_trade).to_pandas()
    session.close()

    #print(df.head())

    #astra
    astra_df = df.loc[df["system"] == "Astra", col_on_snowflake]
    comcode_astra_dict = dict(zip(
        df_itmmas["itmiid"].fillna("").astype(str).str.strip(), 
        zip(df_itmmas["itmit5"].fillna("").astype(str).str.strip(), df_itmmas["itmdes"].fillna("").astype(str).str.strip())
        ))
    item_type_astra_dict = dict(zip(
        df_itmmas["itmiid"].fillna("").astype(str).str.strip(), df_itmmas["itmtyp"].fillna("").astype(str).str.strip()
    ))

    item_kind_astra_dict = dict(zip(
        df_itmmas["itmiid"].fillna("").astype(str).str.strip(), df_itmmas["itmmgl"].fillna("").astype(str).str.strip()
    ))

    fg_set = {'BEEP', 'POLV', 'POLP', 'BEEV', 'PORV', 'PORP'}
    rm_set = {'BEEF', 'POLT', 'PORK', 'BEEW', 'PORW', 'POLW'}

    #Aspen, empty for now from snowflake, for future logic
    #aspen_df = df.loc[df["system"] == "Aspen" or df.loc[df["system"] == "Canopy", col_on_snowflake]
    results = []
    row_len = len(astra_df)
    for i in range(0, row_len): 
        # TODO: change this into write into orders as header_row dic implies
        result =[]
        mapping_header = []

        row = astra_df.iloc[i].to_dict()
        item_id = str(row["item_id"]).strip()
        logging.debug("item_id: %s", item_id)

        bone = row["Bone"]
        if bone != "BNLS" and bone !="B/I":
            print(f"bone should only be BNLS or B/I, but item {item_id} has bone {bone}")
            logging.warning("bone should only be BNLS or B/I, but item %s has bone %s", item_id, bone)

        for key in header:
            if key in row:
                result.append(str(row[key]).strip())
            else:
                result.append(None)

        #product_category_description, product_sub_category_description, product_line_description
        warehouse_id = row["warehouse_id"]
        category = ""
        if warehouse_id == "AYERS":
            category = str(row["product_category_description"]).strip()
        elif warehouse_id == "50th":
            category = str(row["product_sub_category_description"]).strip()
        elif warehouse_id == "Fruitland":
            category = str(row["pack_type"]).strip()
        else:
            logging.warning("unknown warehouse_id occur: %s", warehouse_id)
        mapping_header.append("category")
        result.append(category)

        #placeholder for pricing_formula: TODO:: read directly from weekly excels
        mapping_header.append("pricing_formula")
        result.append("")
        mapping_header.append("warehouse_id")
        result.append(warehouse_id)
        
        #COMCODE
        comcode = ""
        if row["system"] == "Astra":
            if item_id in comcode_astra_dict:
                comcode = str(comcode_astra_dict[item_id][0]).strip()
            if comcode == "":
                logging.warning("no commcode found for item_id %s", item_id)
        elif row["system"] == "Aspen" or row["system"] == "Canopy":
            #comcode_adjest for aspen in future
            pass
            '''"//aspen
            SELECT
                p.""ProductKey""   AS ""ProductKey"",
                p.""ProductCode""  AS ""ProductCode"",
                p.""Comment1""     AS ""Comment1"",
                p.""Comment2""     AS ""Comment2""
            FROM SOURCES.SRC_ASPEN.SRC_ASPEN_IC_PRODUCTS p
            WHERE NOT (p.""Comment1"" IS NULL AND p.""Comment2"" IS NULL)
            ORDER BY p.""ProductKey"";"'''
        else:
            logging.error("System not recognized!! System: %s", row["system"])
        mapping_header.append("COMCODE")
        result.append(comcode)

        #COMCODE_DESCRIPTION
        comcode_description = ""
        if row["system"] == "Astra":
            if item_id in comcode_astra_dict:
                comcode_description = str(comcode_astra_dict[item_id][1]).strip()
        elif row["system"] == "Aspen" or row["system"] == "Canopy":
            pass
            #comcode_desc for aspen in the future
            '''
                WITH products AS (
        SELECT
            p."ProductCode",
            p."Comment1",
            p."Comment2",
            REGEXP_SUBSTR(p."Comment1", '^[[:space:]]*com[[:space:]]*([0-9]+)', 1, 1, 'ie', 1) AS "Comment3"
        FROM SOURCES.SRC_ASPEN.SRC_ASPEN_IC_PRODUCTS p
        WHERE TRIM(p."Comment1") ILIKE 'com%'
    ),
    comcode_desc AS (
        SELECT
            TRIM(m."Comcode") AS "Comcode",
            m."Item"          AS "ComcodeDescription"
        FROM PRD_EDW.FINAL_OUTPUT_MARKET_DATA.COMPLETE_DAILY_MARKET_INDEX_DATA m
        QUALIFY ROW_NUMBER() OVER (PARTITION BY TRIM(m."Comcode") ORDER BY m."DATE" DESC) = 1
    )
    SELECT
        pr."ProductCode",
        pr."Comment1",
        pr."Comment2",
        pr."Comment3",
        pr."Comment3" || COALESCE(TRIM(pr."Comment2"), '') AS "Comment4",
        cd."ComcodeDescription"
    FROM products pr
    LEFT JOIN comcode_desc cd
        ON cd."Comcode" = pr."Comment3"
    ORDER BY pr."ProductCode";
            '''
        else:
            logging.error("System not recognized!! System: %s", row["system"])
        mapping_header.append("COMCODE_DESCRIPTION")
        result.append(comcode_description)
        
        #parse item_type ## ask team to double check for sure
        item_type = ""
        if row["system"] == "Astra":
            item_type = item_type_astra_dict.get(item_id, "")
        else:
            pass
        mapping_header.append("item_type")
        result.append(item_type)

        #parse item_kind
        item_kind = "Other"
        item_kinds = item_kind_astra_dict.get(item_id, "")
        item_kinds = item_kinds.upper()
        if item_kinds in fg_set:
            item_kind = 'Finished Good'
        if item_kinds in rm_set:
            item_kind = 'Raw Material'
        mapping_header.append("item_kind")
        result.append(item_kind)

        #placeholder for Purchase Category, Operations Category, Inventory KPI Category
        mapping_header.append("Purchase Category")
        result.append("")
        mapping_header.append("Operations Category")
        result.append("")
        mapping_header.append("Inventory KPI Category")
        result.append("")

        logging.debug(row["item_description"])
        #parse lean point, only for ground beef
        lean_point = cal_lean_point(row["item_description"])
        mapping_header.append("Lean Point")
        result.append(lean_point)

        #parse net weight/lb
        weight = 0.0
        cases = 0.0
        #sum of the weight / sum of cases for same item (past year)
        dict_item_sum_weight = {}
        dict_item_sum_case = {}
        if row["system"] == 'Aspen' or row["system"] == 'Canopy':
            #grindbeef cal for all items in Canopy 
            weights = numpy.fromstring(row["qty_delivered"], dtype=float, sep=",")
            cases = numpy.fromstring(row["qty_ordered"], dtype=float, sep=",")
        elif row["system"] == 'Astra':
            weights = numpy.fromstring(row["weight"], dtype=float, sep=",")
            cases = numpy.fromstring(row["cases"], dtype=float, sep=",")

        for weight in weights:
            if item_id in dict_item_sum_weight:
                dict_item_sum_weight[item_id] += weight
            else:
                dict_item_sum_weight[item_id] = weight

        for case in cases:
            if item_id in dict_item_sum_case:
                dict_item_sum_case[item_id] += case
            else:
                dict_item_sum_case[item_id] = case

        if dict_item_sum_case[item_id] == 0.0:
            weight_per_lb = 0.0
        else:
            weight_per_lb = float(dict_item_sum_weight[item_id]/dict_item_sum_case[item_id])
        mapping_header.append("Net Weight/Lb")
        result.append(weight_per_lb)

        results.append(result)

        #data audit
        '''COMCODE_DESCRIPTION is the item description. itmdes in ITMMAS is the item's own description, so all 238 output rows have COMCODE_DESCRIPTION equal to item_description. The 13 conflicts are where the file has the real USDA text, e.g. 1723931: B/S LEG MEAT 4/10 CVP vs UB Chicken, East Whl Leg Mt, 4/10 EBP. The description needs to come from a comcode lookup instead, such as COMPLETE_DAILY_MARKET_INDEX_DATA like the Aspen SQL in your comments.
rm_product_class has several values per item. 171 of the 187 conflicts are listagg lists like LBST, LWNG, DTGH, and in 128 of them the file's value is one of the values in the list. Another 17 are cases where the file has 0. This is the same listagg issue as warehouse_id, and needs one rule for picking a single value.'''

    #write into excel
    header = header + mapping_header
    print("Write %d col from header %s of %d col from results, total %d rows" % (len(header), header, len(results[0]), len(results)))
    logging.debug("Write %d col from header %s of %d col from results, total %d rows", len(header), header, len(results[0]), len(results))
    df_result = pandas.DataFrame(results, columns=header)

    #map New Price, Old Price, Difference, Frequency from latest weekly price book by item_id
    df_price = read_price_book(find_latest_price_book())
    df_result = map_price_book(df_result, df_price)

    df_result.to_excel(EXCEL_FLAT_OUT, index=False)

#read from sharepoint to compare item_id in df
#df = sharepoint_auth_read("/sites/Snowflake/Shared Documents/Forms/Master Dimension.xlsx")

        

        
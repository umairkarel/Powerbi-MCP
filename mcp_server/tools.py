from sys import path

path.append('C:\\Program Files\\Microsoft.NET\\ADOMD.NET\\160')
import logging
from typing import Any, Dict, List

from mcp.server.fastmcp import Context
from Microsoft.AnalysisServices.AdomdClient import AdomdSchemaGuid  # type: ignore
from pyadomd import Pyadomd

logger = logging.getLogger("pbi-mcp")


def discover_tables(ctx: Context) -> List[Dict[str, Any]]:
    """
    Discover all user-visible tables in the connected Power BI dataset.

    This MCP tool:
    - Connects to the Power BI dataset using the existing ADOMD connection.
    - Retrieves all table objects excluding internal/system tables.
    - For each table, it extracts:
        * Human-readable description (if available)
        * Relationship metadata between tables
    - Returns these details as a structured list.
    - Results are cached in the PowerBIClient instance to avoid redundant lookups.

    Parameters
    ----------
    ctx : Context
        The MCP execution context, which includes the shared lifespan context 
        containing the PowerBIClient instance.

    Returns
    -------
    List[Dict[str, Any]]
        A list where each item contains:
        {
            "name": <table-name>,
            "description": <table description or fallback>,
            "relationships": <list of related table relationships>
        }

    Raises
    ------
    Exception
        If Power BI is not connected or the query fails.
    """
    powerbi_client = ctx.request_context.lifespan_context["powerbi_client"]

    if not powerbi_client.connected:
        raise Exception("Not connected to Power BI")

    powerbi_client._check_pyadomd()

    # Return cached tables if already discovered
    if powerbi_client.tables:
        return powerbi_client.tables

    tables_list = []
    try:
        with Pyadomd(powerbi_client.connection_string) as pyadomd_conn:
            adomd_connection = pyadomd_conn.conn
            tables_dataset = adomd_connection.GetSchemaDataSet(AdomdSchemaGuid.Tables, None)

            tables_list_obj = getattr(tables_dataset, "Tables", None)
            if tables_list_obj and len(tables_list_obj) > 0:
                schema_table = tables_list_obj[0]
                for row in schema_table.Rows:
                    table_name = row["TABLE_NAME"]
                    if (
                        not table_name.startswith("$")
                        and not table_name.startswith("DateTableTemplate_")
                        and not row["TABLE_SCHEMA"] == "$SYSTEM"
                    ):
                        table_description = powerbi_client._get_table_description(table_name)
                        table_relationships = powerbi_client._get_table_relationships(table_name)

                        tables_list.append(
                            {
                                "name": table_name,
                                "description": table_description or "No description available",
                                "relationships": table_relationships,
                            }
                        )

        powerbi_client.tables = tables_list
        logger.info(f"Discovered {len(tables_list)} tables with relationships")
        return tables_list
    except Exception as e:
        logger.error(f"Failed to discover tables: {str(e)}")
        raise Exception(f"Failed to discover tables: {str(e)}")


def get_table_schema(ctx: Context, table_name: str) -> Dict[str, Any]:
    """
    Retrieve schema and metadata for a given Power BI table.

    This MCP tool:
    - Fetches human-readable table description.
    - Determines whether the table is a physical data table or a measure table.
    - For a physical data table:
        * Executes a lightweight `EVALUATE TOPN(1, <table>)` query to extract column names.
        * Retrieves column metadata such as:
            - Column description
            - Column data types
    - For measure tables:
        * Automatically routes to `get_measures_for_table`.

    Parameters
    ----------
    ctx : Context
        MCP execution context.
    table_name : str
        Name of the Power BI table to inspect.

    Returns
    -------
    Dict[str, Any]
        If data table:
            {
                "table_name": str,
                "type": "data_table",
                "description": str,
                "columns": [
                    { "name": str, "description": str, "data_type": str }
                ]
            }

        If measure table:
            {
                "table_name": str,
                "type": "measure_table",
                "description": str,
                "measures": [...]
            }

    Raises
    ------
    Exception
        If Power BI is not connected or schema retrieval fails.
    """
    powerbi_client = ctx.request_context.lifespan_context["powerbi_client"]

    if not powerbi_client.connected:
        raise Exception("Not connected to Power BI")

    powerbi_client._check_pyadomd()

    try:
        with Pyadomd(powerbi_client.connection_string) as conn:
            cursor = conn.cursor()
            table_description = powerbi_client._get_table_description(table_name)

            try:
                dax_query = f"EVALUATE TOPN(1, '{table_name}')"
                cursor.execute(dax_query)
                columns = [desc[0] for desc in cursor.description]
                cursor.close()

                column_descriptions = powerbi_client._get_column_descriptions(table_name)

                enhanced_columns = []
                for col_name in columns:
                    col_description = None
                    col_data_type = None

                    # Attempt exact metadata match
                    for col_info in column_descriptions:
                        if col_info["name"] == col_name:
                            col_description = col_info["description"]
                            col_data_type = col_info["data_type"]
                            break

                    # Fallback match removing table prefix if needed
                    if not col_description:
                        if "[" in col_name and "]" in col_name:
                            clean_col_name = col_name.split("[")[1].replace("]", "")
                        else:
                            clean_col_name = col_name

                        for col_info in column_descriptions:
                            if col_info["name"] == clean_col_name:
                                col_description = col_info["description"]
                                col_data_type = col_info["data_type"]
                                logger.debug(f"Matched column '{col_name}' with '{clean_col_name}'")
                                break

                    enhanced_columns.append(
                        {
                            "name": col_name,
                            "description": col_description or "No description available",
                            "data_type": col_data_type,
                        }
                    )

                return {
                    "table_name": table_name,
                    "type": "data_table",
                    "description": table_description or "No description available",
                    "columns": enhanced_columns,
                }

            except Exception:
                cursor.close()
                measure_info = powerbi_client.get_measures_for_table(table_name)
                measure_info["description"] = table_description or "No description available"
                return measure_info

    except Exception as e:
        logger.error(f"Failed to get schema for table '{table_name}': {str(e)}")
        raise Exception(f"Failed to get schema for table '{table_name}': {str(e)}")


def get_measures_for_table(ctx: Context, table_name: str) -> Dict[str, Any]:
    """
    Retrieve all DAX measures defined in a given measure group/table.

    This MCP tool:
    - Locates the table's internal ID from `$SYSTEM.TMSCHEMA_TABLES`.
    - Fetches all measures from `$SYSTEM.TMSCHEMA_MEASURES` belonging to that table.
    - Returns clean structured output containing:
        * Measure name
        * Raw DAX expression text

    Parameters
    ----------
    ctx : Context
        MCP execution context.
    table_name : str
        Name of the table whose measures should be retrieved.

    Returns
    -------
    Dict[str, Any]
        {
            "table_name": str,
            "type": "measure_table",
            "measures": [
                { "name": str, "dax": str }
            ]
        }

        If table not found:
        {
            "table_name": str,
            "type": "unknown",
            "measures": []
        }

        If error occurs:
        {
            "table_name": str,
            "type": "error",
            "error": str
        }
    """
    powerbi_client = ctx.request_context.lifespan_context["powerbi_client"]

    if not powerbi_client.connected:
        raise Exception("Not connected to Power BI")

    powerbi_client._check_pyadomd()
    try:
        with Pyadomd(powerbi_client.connection_string) as conn:
            id_cursor = conn.cursor()
            id_query = f"SELECT [ID] FROM $SYSTEM.TMSCHEMA_TABLES WHERE [Name] = '{table_name}'"
            id_cursor.execute(id_query)
            table_id_result = id_cursor.fetchone()
            id_cursor.close()

            if not table_id_result:
                return {"table_name": table_name, "type": "unknown", "measures": []}

            table_id = list(table_id_result)[0]

            measure_cursor = conn.cursor()
            measure_query = (
                f"SELECT [Name], [Expression] "
                f"FROM $SYSTEM.TMSCHEMA_MEASURES "
                f"WHERE [TableID] = {table_id} "
                f"ORDER BY [Name]"
            )
            measure_cursor.execute(measure_query)
            measures = measure_cursor.fetchall()
            measure_cursor.close()

            return {
                "table_name": table_name,
                "type": "measure_table",
                "measures": [{"name": m[0], "dax": m[1]} for m in measures],
            }

    except Exception as e:
        logger.error(f"Failed to get measures for table '{table_name}': {str(e)}")
        return {"table_name": table_name, "type": "error", "error": str(e)}


def execute_dax_query(ctx: Context, dax_query: str) -> List[Dict[str, Any]]:
    """
    Execute any DAX query against the connected Power BI dataset.

    This MCP tool:
    - Runs a DAX query directly via ADOMD.NET.
    - Converts the result cursor into a structured list of dictionaries
      where each dictionary represents one row and keys represent column names.

    Parameters
    ----------
    ctx : Context
        MCP execution context.
    dax_query : str
        The raw DAX query to execute.

    Returns
    -------
    List[Dict[str, Any]]
        A list of rows in the format:
        [
            { "<column-name>": <value>, ... }
        ]

    Raises
    ------
    Exception
        If Power BI is not connected or query execution fails.
    """
    powerbi_client = ctx.request_context.lifespan_context["powerbi_client"]

    if not powerbi_client.connected:
        raise Exception("Not connected to Power BI")

    powerbi_client._check_pyadomd()

    logger.info(f"Executing DAX query: {dax_query}")

    try:
        with Pyadomd(powerbi_client.connection_string) as conn:
            cursor = conn.cursor()
            cursor.execute(dax_query)

            headers = [desc[0] for desc in cursor.description]
            rows = cursor.fetchall()
            cursor.close()

            results = [dict(zip(headers, row)) for row in rows]

            logger.info(f"Query returned {len(results)} rows")
            return results

    except Exception as e:
        logger.error(f"DAX query failed: {str(e)}")
        raise Exception(f"DAX query failed: {str(e)}")

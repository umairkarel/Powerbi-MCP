from sys import path

path.append('C:\\Program Files\\Microsoft.NET\\ADOMD.NET\\160')
import logging
from typing import Any, Dict, List

from mcp.server.fastmcp import Context
from Microsoft.AnalysisServices.AdomdClient import AdomdSchemaGuid  # type: ignore
from pyadomd import Pyadomd

logger = logging.getLogger("pbi-mcp")

def discover_tables(ctx: Context) -> List[Dict[str, Any]]:
    """Discover all user-facing tables in the dataset with their descriptions and relationships"""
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
                        # Get table description from TMSCHEMA_TABLES
                        table_description = powerbi_client._get_table_description_direct(table_name)

                        # Get relationships for this table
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
    """Get schema information for a specific table including description and column descriptions"""
    powerbi_client = ctx.request_context.lifespan_context["powerbi_client"]

    if not powerbi_client.connected:
        raise Exception("Not connected to Power BI")

    powerbi_client._check_pyadomd()

    try:
        with Pyadomd(powerbi_client.connection_string) as conn:
            cursor = conn.cursor()

            # Get table description
            table_description = powerbi_client._get_table_description_direct(table_name)

            # Try to get column information
            try:
                dax_query = f"EVALUATE TOPN(1, '{table_name}')"
                cursor.execute(dax_query)
                columns = [desc[0] for desc in cursor.description]
                cursor.close()

                # Get column descriptions from TMSCHEMA_COLUMNS
                column_descriptions = powerbi_client._get_column_descriptions(table_name)

                # Create enhanced columns list with descriptions
                enhanced_columns = []
                for col_name in columns:
                    # Find description for this column
                    col_description = None
                    col_data_type = None

                    # Try exact match first
                    for col_info in column_descriptions:
                        if col_info["name"] == col_name:
                            col_description = col_info["description"]
                            col_data_type = col_info["data_type"]
                            break

                    # If no exact match, try partial match (remove table prefix if present)
                    if not col_description:
                        # Extract column name from format like "Employee Skills[Id]" -> "Id"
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

                    # Create enhanced column info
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
            except Exception as exp:  # noqa: F841
                # This might be a measure table
                cursor.close()
                measure_info = powerbi_client.get_measures_for_table(table_name)
                measure_info["description"] = table_description or "No description available"
                return measure_info

    except Exception as e:
        logger.error(f"Failed to get schema for table '{table_name}': {str(e)}")
        raise Exception(f"Failed to get schema for table '{table_name}': {str(e)}")


def get_measures_for_table(ctx: Context, table_name: str) -> Dict[str, Any]:
    """Get measures for a measure table"""
    powerbi_client = ctx.request_context.lifespan_context["powerbi_client"]

    if not powerbi_client.connected:
        raise Exception("Not connected to Power BI")

    powerbi_client._check_pyadomd()
    try:
        with Pyadomd(powerbi_client.connection_string) as conn:
            # Get table ID
            id_cursor = conn.cursor()
            id_query = f"SELECT [ID] FROM $SYSTEM.TMSCHEMA_TABLES WHERE [Name] = '{table_name}'"
            id_cursor.execute(id_query)
            table_id_result = id_cursor.fetchone()
            id_cursor.close()

            if not table_id_result:
                return {"table_name": table_name, "type": "unknown", "measures": []}

            table_id = list(table_id_result)[0]

            # Get measures
            measure_cursor = conn.cursor()
            measure_query = f"SELECT [Name], [Expression] FROM $SYSTEM.TMSCHEMA_MEASURES WHERE [TableID] = {table_id} ORDER BY [Name]"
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
    """Execute a DAX query and return results"""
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

            # Convert to list of dictionaries
            results = []
            for row in rows:
                results.append(dict(zip(headers, row)))

            logger.info(f"Query returned {len(results)} rows")
            return results

    except Exception as e:
        logger.error(f"DAX query failed: {str(e)}")
        raise Exception(f"DAX query failed: {str(e)}")

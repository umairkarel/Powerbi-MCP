import asyncio
import logging
from concurrent.futures import ThreadPoolExecutor
from sys import path
from typing import Any, Dict, List, Optional

path.append(r"C:\Program Files\Microsoft.NET\ADOMD.NET\160")

from azure.identity import DefaultAzureCredential  # noqa: F401
from msal import ConfidentialClientApplication, PublicClientApplication
from pyadomd import Pyadomd

logger = logging.getLogger('pbi-mcp')

class PowerBIClient:
    def __init__(self):
        self.connection_string = None
        self.connected = False
        self.tables = []
        self.metadata = {}
        self._executor = ThreadPoolExecutor(max_workers=5)

    def _check_pyadomd(self):
        if Pyadomd is None:
            raise Exception("Pyadomd library not available. Ensure .NET runtime and ADOMD.NET are installed")

    def connect(
        self,
        xmla_endpoint: str,
        connection_type: str,
        auth_method: str = None,
        initial_catalog: str = None,
        tenant_id: str = None,
        client_id: str = None,
        client_secret: str = None,
        username: str = None,
        password: str = None,
    ):
        """
        Build connection string for Power BI XMLA or Local SSAS.

        connection_type:
            "powerbi" or "local"

        auth_method (when connection_type == "powerbi"):
            "username_password"
            "service_principal"
            "managed_identity"

        Does not test the connection — call test_connection() separately.
        """
        self._check_pyadomd()

        # =============================================================
        # Local SSAS (Windows auth)
        # =============================================================
        if connection_type == "local":
            self.connection_string = (
                f"Provider=MSOLAP;"
                f"Data Source={xmla_endpoint};"
                # f"Integrated Security=SSPI;"
            )
            if initial_catalog:
                self.connection_string += f"Initial Catalog={initial_catalog};"
            return

        # =============================================================
        # Power BI service authentication
        # =============================================================
        if not auth_method:
            raise ValueError("Authentication method (auth_method) must be specified for Power BI connection")

        token = None

        # ---- Username & Password ----
        if auth_method == "username_password":
            if not (tenant_id and client_id and username and password):
                raise ValueError("username_password requires tenant_id, client_id, username, password")

            app = PublicClientApplication(
                client_id,
                authority=f"https://login.microsoftonline.com/{tenant_id}"
            )
            result = app.acquire_token_by_username_password(
                username=username,
                password=password,
                scopes=["https://analysis.windows.net/powerbi/api/.default"]
            )
            if "access_token" not in result:
                raise Exception("Failed to acquire token using username/password")
            token = result["access_token"]

        # ---- Service Principal ----
        elif auth_method == "service_principal":
            if not (tenant_id and client_id and client_secret):
                raise ValueError("service_principal requires tenant_id, client_id, client_secret")

            app = ConfidentialClientApplication(
                client_id,
                client_credential=client_secret,
                authority=f"https://login.microsoftonline.com/{tenant_id}"
            )
            result = app.acquire_token_for_client(
                scopes=["https://analysis.windows.net/powerbi/api/.default"]
            )
            if "access_token" not in result:
                raise Exception("Failed to acquire token using service principal")
            token = result["access_token"]

        # ---- Managed Identity ----
        elif auth_method == "managed_identity":
            from azure.identity import DefaultAzureCredential
            credential = DefaultAzureCredential()
            token_obj = credential.get_token(
                "https://analysis.windows.net/powerbi/api/.default"
            )
            token = token_obj.token

        else:
            raise ValueError(f"Unsupported auth_method: {auth_method}")

        # Build connection string
        self.connection_string = (
            f"Provider=MSOLAP;"
            f"Data Source={xmla_endpoint};"
            f"Initial Catalog={initial_catalog};"
            f"User ID=;"
            f"Password={token};"
            f"Persist Security Info=True;"
        )


    async def test_connection(self) -> bool:
        """
        Asynchronously tests the connection using the previously built connection_string.
        Uses run_in_executor to avoid blocking the event loop.

        Returns:
            True if connection succeeds.
        
        Raises:
            Exception if connection fails.
        """
        if not getattr(self, "connection_string", None):
            raise RuntimeError("Connection string is not set. Call connect() first.")

        loop = asyncio.get_running_loop()

        def _try_connect():
            try:
                with Pyadomd(self.connection_string):
                    self.connected = True
                    logger.info("Connection test successful.")
                    return True
            except Exception as e:
                self.connected = False
                logger.error(f"Connection test failed: {e}")
                raise

        # Offload blocking call to executor
        return await loop.run_in_executor(self._executor, _try_connect)

    def _get_table_description_direct(self, table_name: str) -> Optional[str]:
        """Get table description using direct Pyadomd connection"""
        try:
            with Pyadomd(self.connection_string) as conn:
                cursor = conn.cursor()
                # Try different approaches to get table description

                # First try: Direct query
                desc_query = f"SELECT [Description] FROM $SYSTEM.TMSCHEMA_TABLES WHERE [Name] = '{table_name}'"
                logger.debug(f"Trying query: {desc_query}")
                cursor.execute(desc_query)
                results = cursor.fetchall()  # Use fetchall instead of fetchone
                cursor.close()

                if results and len(results) > 0:
                    result = results[0]
                    if result and len(result) > 0 and result[0]:
                        logger.debug(f"Found description for {table_name}: {result[0]}")
                        return str(result[0])
                    else:
                        logger.debug(f"Description is empty for table {table_name}")
                else:
                    logger.debug(f"No results found for table {table_name}")

                # Second try: Show all columns to understand the schema
                cursor = conn.cursor()
                debug_query = "SELECT TOP 5 [Name], [Description] FROM $SYSTEM.TMSCHEMA_TABLES"
                logger.debug(f"Debug query: {debug_query}")
                cursor.execute(debug_query)
                debug_results = cursor.fetchall()
                cursor.close()

                logger.debug(f"Debug results from TMSCHEMA_TABLES: {debug_results}")

                return None
        except Exception as e:
            logger.debug(f"Failed to get description for table '{table_name}': {str(e)}")
            return None

    def _get_table_relationships(self, table_name: str) -> List[Dict[str, Any]]:
        """Get relationships for a specific table"""
        try:
            with Pyadomd(self.connection_string) as conn:
                # First get the table ID
                cursor = conn.cursor()
                table_id_query = f"SELECT [ID] FROM $SYSTEM.TMSCHEMA_TABLES WHERE [Name] = '{table_name}'"
                logger.debug(f"Table ID query: {table_id_query}")
                cursor.execute(table_id_query)
                table_id_result = cursor.fetchone()
                logger.debug(f"fetchone() returned: {table_id_result} (type: {type(table_id_result)})")

                if not table_id_result:
                    cursor.close()
                    logger.debug(f"Table ID not found for {table_name}")
                    return []

                # fetchone() returns a generator that yields tuples, we need the first value from the first tuple
                table_id_tuple = list(table_id_result)[0]  # Get first tuple from generator: (13,)
                table_id = table_id_tuple[0]  # Get the integer from the tuple: 13
                cursor.close()
                logger.debug(f"Found table ID {table_id} (type: {type(table_id)}) for table '{table_name}'")
                relationships = []

                # First, let's see what relationships exist in the model at all
                cursor = conn.cursor()
                all_rels_query = "SELECT [FromTableID], [ToTableID], [IsActive] FROM $SYSTEM.TMSCHEMA_RELATIONSHIPS"
                logger.debug(f"All relationships query: {all_rels_query}")
                cursor.execute(all_rels_query)
                all_rels = cursor.fetchall()
                cursor.close()
                logger.debug(f"Found {len(all_rels)} total relationships in model: {all_rels}")

                # Get relationships where this table is the "From" table (Many side)
                cursor = conn.cursor()
                from_rel_query = f"""
                SELECT
                    [ToTableID], [ToColumnID], [FromColumnID],
                    [IsActive], [Type], [CrossFilteringBehavior],
                    [FromCardinality], [ToCardinality]
                FROM $SYSTEM.TMSCHEMA_RELATIONSHIPS
                WHERE [FromTableID] = {table_id}
                """
                logger.debug(f"From relationships query: {from_rel_query}")
                cursor.execute(from_rel_query)
                from_relationships = cursor.fetchall()
                cursor.close()
                logger.debug(
                    f"Found {len(from_relationships)} 'from' relationships for table {table_name}: {from_relationships}"
                )

                # Process "From" relationships (where current table is Many side)
                for rel in from_relationships:
                    to_table_id, to_column_id, from_column_id = rel[0], rel[1], rel[2]
                    is_active, _, cross_filter = rel[3], rel[4], rel[5]
                    from_cardinality, to_cardinality = rel[6], rel[7]

                    # Get related table name
                    cursor = conn.cursor()
                    to_table_query = f"SELECT [Name] FROM $SYSTEM.TMSCHEMA_TABLES WHERE [ID] = {to_table_id}"
                    cursor.execute(to_table_query)
                    to_table_result = cursor.fetchone()

                    if to_table_result:
                        to_table_name = list(to_table_result)[0][0]  # Extract string from tuple
                        cursor.close()

                        # Get column names
                        cursor = conn.cursor()
                        from_col_query = (
                            f"SELECT [ExplicitName] FROM $SYSTEM.TMSCHEMA_COLUMNS WHERE [ID] = {from_column_id}"
                        )
                        cursor.execute(from_col_query)
                        from_col_result = cursor.fetchone()
                        from_col_name = (
                            list(from_col_result)[0][0] if from_col_result else None
                        )  # Extract string from tuple
                        cursor.close()

                        cursor = conn.cursor()
                        to_col_query = (
                            f"SELECT [ExplicitName] FROM $SYSTEM.TMSCHEMA_COLUMNS WHERE [ID] = {to_column_id}"
                        )
                        cursor.execute(to_col_query)
                        to_col_result = cursor.fetchone()
                        to_col_name = list(to_col_result)[0][0] if to_col_result else None  # Extract string from tuple
                        cursor.close()

                        if from_col_name and to_col_name:
                            relationships.append(
                                {
                                    "relatedTable": to_table_name,
                                    "fromColumn": from_col_name,
                                    "toColumn": to_col_name,
                                    "cardinality": self._format_cardinality(from_cardinality, to_cardinality),
                                    "isActive": bool(is_active),
                                    "crossFilterDirection": self._format_cross_filter(cross_filter),
                                    "relationshipType": "Many-to-One",
                                }
                            )
                    else:
                        cursor.close()

                # Get relationships where this table is the "To" table (One side)
                cursor = conn.cursor()
                to_rel_query = f"""
                SELECT
                    [FromTableID], [FromColumnID], [ToColumnID],
                    [IsActive], [Type], [CrossFilteringBehavior],
                    [FromCardinality], [ToCardinality]
                FROM $SYSTEM.TMSCHEMA_RELATIONSHIPS
                WHERE [ToTableID] = {table_id}
                """
                logger.debug(f"To relationships query: {to_rel_query}")
                cursor.execute(to_rel_query)
                to_relationships = cursor.fetchall()
                cursor.close()
                logger.debug(
                    f"Found {len(to_relationships)} 'to' relationships for table {table_name}: {to_relationships}"
                )

                # Process "To" relationships (where current table is One side)
                for rel in to_relationships:
                    from_table_id, from_column_id, to_column_id = rel[0], rel[1], rel[2]
                    is_active, _, cross_filter = rel[3], rel[4], rel[5]
                    from_cardinality, to_cardinality = rel[6], rel[7]

                    # Get related table name
                    cursor = conn.cursor()
                    from_table_query = f"SELECT [Name] FROM $SYSTEM.TMSCHEMA_TABLES WHERE [ID] = {from_table_id}"
                    cursor.execute(from_table_query)
                    from_table_result = cursor.fetchone()

                    if from_table_result:
                        from_table_name = list(from_table_result)[0][0]  # Extract string from tuple
                        cursor.close()

                        # Get column names
                        cursor = conn.cursor()
                        from_col_query = (
                            f"SELECT [ExplicitName] FROM $SYSTEM.TMSCHEMA_COLUMNS WHERE [ID] = {from_column_id}"
                        )
                        cursor.execute(from_col_query)
                        from_col_result = cursor.fetchone()
                        from_col_name = (
                            list(from_col_result)[0][0] if from_col_result else None
                        )  # Extract string from tuple
                        cursor.close()

                        cursor = conn.cursor()
                        to_col_query = (
                            f"SELECT [ExplicitName] FROM $SYSTEM.TMSCHEMA_COLUMNS WHERE [ID] = {to_column_id}"
                        )
                        cursor.execute(to_col_query)
                        to_col_result = cursor.fetchone()
                        to_col_name = list(to_col_result)[0][0] if to_col_result else None  # Extract string from tuple
                        cursor.close()

                        if from_col_name and to_col_name:
                            relationships.append(
                                {
                                    "relatedTable": from_table_name,
                                    "fromColumn": to_col_name,  # Current table column
                                    "toColumn": from_col_name,  # Related table column
                                    "cardinality": self._format_cardinality(to_cardinality, from_cardinality),
                                    "isActive": bool(is_active),
                                    "crossFilterDirection": self._format_cross_filter(cross_filter),
                                    "relationshipType": "One-to-Many",
                                }
                            )
                    else:
                        cursor.close()

                logger.debug(f"Found {len(relationships)} relationships for table {table_name}")
                return relationships

        except Exception as e:
            logger.warning(f"Failed to get relationships for table '{table_name}': {str(e)}")
            import traceback

            logger.debug(f"Traceback: {traceback.format_exc()}")
            return []

    def _get_column_descriptions(self, table_name: str) -> List[Dict[str, Any]]:
        """Get column descriptions for a specific table"""
        try:
            with Pyadomd(self.connection_string) as conn:
                # First get the table ID
                cursor = conn.cursor()
                table_id_query = f"SELECT [ID] FROM $SYSTEM.TMSCHEMA_TABLES WHERE [Name] = '{table_name}'"
                logger.debug(f"Table ID query for column descriptions: {table_id_query}")
                cursor.execute(table_id_query)
                table_id_result = cursor.fetchone()

                if not table_id_result:
                    cursor.close()
                    logger.debug(f"Table ID not found for {table_name}")
                    return []

                # Extract table ID from generator and tuple
                table_id_tuple = list(table_id_result)[0]  # Get first tuple from generator
                table_id = table_id_tuple[0]  # Get the integer from the tuple
                cursor.close()
                logger.debug(f"Found table ID: {table_id} for column descriptions")

                # Get column descriptions from TMSCHEMA_COLUMNS
                cursor = conn.cursor()
                columns_query = f"""
                SELECT
                    [ExplicitName] as ColumnName,
                    [Description] as ColumnDescription,
                    [ExplicitDataType] as DataType
                FROM $SYSTEM.TMSCHEMA_COLUMNS
                WHERE [TableID] = {table_id}
                ORDER BY [ExplicitName]
                """
                logger.debug(f"Columns query: {columns_query}")
                cursor.execute(columns_query)
                columns_results = cursor.fetchall()
                cursor.close()

                logger.debug(f"Found {len(columns_results)} columns with metadata")

                # Process results
                column_descriptions = []
                for col_result in columns_results:
                    col_name = col_result[0] if col_result[0] else "Unknown"
                    col_description = col_result[1] if len(col_result) > 1 and col_result[1] else None
                    col_data_type = col_result[2] if len(col_result) > 2 else None

                    column_descriptions.append(
                        {"name": col_name, "description": col_description, "data_type": col_data_type}
                    )

                    # Debug output
                    desc_text = col_description if col_description else "No description"
                    logger.debug(f"Column {col_name} ({col_data_type}): {desc_text}")

                return column_descriptions

        except Exception as e:
            logger.warning(f"Failed to get column descriptions for table '{table_name}': {str(e)}")
            import traceback

            logger.debug(f"Traceback: {traceback.format_exc()}")
            return []

    def _format_cardinality(self, from_cardinality: int, to_cardinality: int) -> str:
        """Format cardinality based on numeric codes"""
        cardinality_map = {1: "One", 2: "Many"}
        from_card = cardinality_map.get(from_cardinality, "Unknown")
        to_card = cardinality_map.get(to_cardinality, "Unknown")
        return f"{from_card}-to-{to_card}"

    def _format_cross_filter(self, cross_filter_behavior: int) -> str:
        """Format cross filter direction based on numeric codes"""
        cross_filter_map = {1: "Single", 2: "Both", 3: "Automatic", 4: "None"}
        return cross_filter_map.get(cross_filter_behavior, "Unknown")

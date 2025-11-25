"""MCP server for PowerBI."""

import argparse
import logging
import os
from contextlib import asynccontextmanager
from typing import Optional

from dotenv import load_dotenv
from mcp.server.fastmcp import FastMCP

from mcp_server.powerbi_client import PowerBIClient
from mcp_server.tools import (
    discover_tables,
    execute_dax_query,
    get_measures_for_table,
    get_table_schema,
)

# Set up logging
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s - %(name)s - %(levelname)s - %(message)s",
)
logger = logging.getLogger("pbi-mcp")

# Load environment variables from .env file if it exists
load_dotenv()


@asynccontextmanager
async def lifespan(server: FastMCP):
    """
    Manage server lifecycle and resources.
    
    Args:
        server: The FastMCP server instance
    """
    # Initialize PowerBI client
    xmla_endpoint = os.environ.get("XMLA_ENDPOINT")
    if xmla_endpoint:
        logger.info(f"Using XMLA endpoint from environment: {xmla_endpoint}")
    else:
        logger.warning("No default XMLA endpoint provided")
    
    powerbiClient = PowerBIClient()
    powerbiClient.connect(xmla_endpoint=xmla_endpoint, connection_type="local")
    
    try:
        # Verify authentication
        await powerbiClient.test_connection()
        logger.info("PowerBI Model connected successfully")
        yield {"powerbi_client": powerbiClient}
    except Exception as e:
        logger.error(f"Error initializing PowerBI client: {e}")
        # Still yield to allow operation with manual property IDs
        yield {"powerbi_client": powerbiClient}
    finally:
        # Clean up any resources
        # await powerbiClient.close()
        logger.info("PowerBI client closed")


def create_server(xmla_endpoint: Optional[str] = None) -> FastMCP:
    """
    Create and configure the MCP server.
    
    Args:
        xmla_endpoint: Optional default XMLA endpoint for PowerBI
    
    Returns:
        Configured FastMCP server
    """
    # Set property ID in environment if provided
    if xmla_endpoint:
        os.environ["XMLA_ENDPOINT"] = xmla_endpoint
    
    # Create MCP server
    server = FastMCP(
        "PowerBI",
        lifespan=lifespan,
    )
    
    # Register tools
    server.tool()(discover_tables)
    server.tool()(get_table_schema)
    server.tool()(execute_dax_query)
    server.tool()(get_measures_for_table)

    return server


def main():
    """Main entry point for the MCP server."""
    parser = argparse.ArgumentParser(description="MCP server for Powerbi")
    parser.add_argument(
        "--xmla-endpoint",
        help="Default Powerbi xmla endpoint",
        default=os.environ.get("XMLA_ENDPOINT"),
    )
    parser.add_argument(
        "--transport",
        help="Transport to use (stdio or sse)",
        choices=["stdio", "sse"],
        default="stdio",
    )
    parser.add_argument(
        "--port",
        help="Port for SSE transport",
        type=int,
        default=8000,
    )
    parser.add_argument(
        "--host",
        help="Host for SSE transport",
        default="localhost",
    )
    parser.add_argument(
        "--debug", 
        help="Enable debug logging", 
        action="store_true"
    )
    
    args = parser.parse_args()
    
    if args.debug:
        logging.getLogger().setLevel(logging.DEBUG)
        logger.setLevel(logging.DEBUG)
        logger.debug("Debug logging enabled")
    
    # Create server
    server = create_server(args.xmla_endpoint)
    
    # Run with appropriate transport
    if args.transport == "stdio":
        logger.info("Starting server with stdio transport")
        server.run(transport="stdio")
    else:
        logger.info(f"Starting server with SSE transport on {args.host}:{args.port}")
        server.run(transport="sse", host=args.host, port=args.port)


if __name__ == "__main__":
    main()

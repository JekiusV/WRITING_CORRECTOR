"""Exercise actual MCP initialization and schema over a subprocess stdio pipe."""
import asyncio
import sys
from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client


def test_stdio_discovery():
    async def run():
        params = StdioServerParameters(command=sys.executable,
                                       args=['-m', 'word_live_mcp.server'])
        async with stdio_client(params) as (read, write):
            async with ClientSession(read, write) as session:
                initialized = await session.initialize()
                assert initialized.serverInfo.name == 'word-live'
                result = await session.list_tools()
                names = {tool.name for tool in result.tools}
                assert names == {'list_documents', 'create_snapshot', 'read_blocks',
                                 'apply_corrections', 'get_change_report', 'save_document'}
                correction = next(t for t in result.tools if t.name == 'apply_corrections')
                assert 'edits' in correction.inputSchema['properties']
                if sys.platform != 'win32':
                    result = await session.call_tool('list_documents', {})
                    assert result.isError
                    assert 'Windows Python' in str(result.content)
    asyncio.run(run())

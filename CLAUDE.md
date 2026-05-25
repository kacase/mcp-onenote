# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Build Commands
- `npm run build` - Build the TypeScript project
- `npm test` - Run tests (when implemented)
- `npm run lint` - Lint the code (when implemented)
- `npm start` - Start the MCP server (when implemented)

## Code Style Guidelines
- **TypeScript**: Use strict typing with explicit return types
- **Formatting**: Follow 2-space indentation, trailing commas
- **Imports**: Group by external packages first, then internal modules
- **Naming**: camelCase for variables/functions, PascalCase for classes/types
- **Error Handling**: Use typed error responses when possible
- **Modules**: Use ES modules (type: "module" is set in package.json)
- **SDK Usage**: Follow @modelcontextprotocol/sdk patterns for tools and resources

## Project Structure
- `/src` - TypeScript source files
- `/build` - Compiled JavaScript output

This project is a model context protocol server for Microsoft OneNote. It allows Claude to:

1. **Notebook functionality**:
   - List all notebooks
   - Create new notebooks
   - Get notebook details
   - Delete notebooks

2. **Section functionality**:
   - List sections in a notebook
   - Create new sections
   - Get section details
   - Delete sections

3. **Page functionality**:
   - List pages in a section
   - Create new pages
   - Get page content
   - Update page content
   - Delete pages

The server uses the Microsoft Graph API to interact with OneNote's notebook structure and content management.

## Environment Variables
- `ONENOTE_DEFAULT_NOTEBOOK` - Default notebook name or ID to use when not specified
- `ONENOTE_DEFAULT_SECTION` - Default section name or ID to use when not specified

## OAuth and Authentication Notes
- Reference implementation: https://raw.githubusercontent.com/modelcontextprotocol/typescript-sdk/refs/heads/main/src/examples/server/simpleStreamableHttp.ts
- Investigating Microsoft OAuth middleware and Entra ID integration
- Discussion reference: https://github.com/modelcontextprotocol/modelcontextprotocol/pull/284

## MSAL and Authorization Specifications
- MSAL Tutorial: https://learn.microsoft.com/en-us/entra/identity-platform/tutorial-v2-nodejs-webapp-msal
- Authorization Specification: https://modelcontextprotocol.io/specification/2025-03-26/basic/authorization
- Use official Microsoft packages for lean implementation
- Implement streamable HTTP as per: https://modelcontextprotocol.io/specification/draft/basic/transports#streamable-http

## OneNote MCP Server Specifications
- This is an MCP Server for Microsoft One Note
- The user should be able to define a default notebook and section as environment variables
- Should include all default endpoints for OneNote the Graph API offers
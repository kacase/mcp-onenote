import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { z } from "zod";
import { 
  CreateNotebookSchema,
  CreateSectionSchema,
  CreatePageSchema,
  UpdatePageSchema,
  ListNotebooksQuerySchema,
  ListSectionsQuerySchema,
  ListPagesQuerySchema,
  SearchPagesQuerySchema,
  CopyPageSchema,
  GetPageContentSchema
} from "./types.js";
import { graphClient } from "./graphClient.js";

export function setupMcpServer(): McpServer {
  const server = new McpServer({
    name: "onenote-mcp",
    version: "1.0.0"
  });

  // ============= Notebook Tools =============

  server.tool(
    "listNotebooks",
    "Lists all notebooks accessible to the user",
    ListNotebooksQuerySchema.shape,
    async (params = {}) => {
      try {
        const notebooks = await graphClient.listNotebooks(params);

        const formattedNotebooks = notebooks.map(notebook => ({
          id: notebook.id,
          displayName: notebook.displayName,
          isDefault: notebook.isDefault || false,
          isShared: notebook.isShared || false,
          userRole: notebook.userRole || 'Unknown',
          createdDateTime: notebook.createdDateTime ? new Date(notebook.createdDateTime).toLocaleString() : 'Unknown',
          lastModifiedDateTime: notebook.lastModifiedDateTime ? new Date(notebook.lastModifiedDateTime).toLocaleString() : 'Unknown',
          oneNoteWebUrl: notebook.links?.oneNoteWebUrl?.href || 'Not available'
        }));

        return {
          content: [
            {
              type: "text",
              text: JSON.stringify(formattedNotebooks, null, 2)
            }
          ]
        };
      } catch (error) {
        return {
          content: [
            {
              type: "text",
              text: `Error listing notebooks: ${error instanceof Error ? error.message : String(error)}`
            }
          ],
          isError: true
        };
      }
    }
  );

  server.tool(
    "createNotebook",
    "Creates a new notebook",
    CreateNotebookSchema.shape,
    async (params = {}) => {
      try {
        const notebook = await graphClient.createNotebook(params);
        
        return {
          content: [
            {
              type: "text",
              text: JSON.stringify(notebook, null, 2)
            }
          ]
        };
      } catch (error) {
        return {
          content: [
            {
              type: "text",
              text: `Error creating notebook: ${error instanceof Error ? error.message : String(error)}`
            }
          ],
          isError: true
        };
      }
    }
  );

  server.tool(
    "getNotebook",
    "Gets details of a specific notebook",
    {
      notebookId: z.string().describe("ID of the notebook to retrieve")
    },
    async (params) => {
      try {
        const notebook = await graphClient.getNotebook(params.notebookId);
        
        return {
          content: [
            {
              type: "text",
              text: JSON.stringify(notebook, null, 2)
            }
          ]
        };
      } catch (error) {
        return {
          content: [
            {
              type: "text",
              text: `Error getting notebook: ${error instanceof Error ? error.message : String(error)}`
            }
          ],
          isError: true
        };
      }
    }
  );

  server.tool(
    "deleteNotebook",
    "Deletes a notebook",
    {
      notebookId: z.string().describe("ID of the notebook to delete")
    },
    async (params) => {
      try {
        await graphClient.deleteNotebook(params.notebookId);
        
        return {
          content: [
            {
              type: "text",
              text: `Notebook ${params.notebookId} successfully deleted`
            }
          ]
        };
      } catch (error) {
        return {
          content: [
            {
              type: "text",
              text: `Error deleting notebook: ${error instanceof Error ? error.message : String(error)}`
            }
          ],
          isError: true
        };
      }
    }
  );

  // ============= Section Tools =============

  server.tool(
    "listSections",
    "Lists sections in a notebook",
    ListSectionsQuerySchema.shape,
    async (params = {}) => {
      try {
        const sections = await graphClient.listSections(params);

        const formattedSections = sections.map(section => ({
          id: section.id,
          displayName: section.displayName,
          isDefault: section.isDefault || false,
          createdDateTime: section.createdDateTime ? new Date(section.createdDateTime).toLocaleString() : 'Unknown',
          lastModifiedDateTime: section.lastModifiedDateTime ? new Date(section.lastModifiedDateTime).toLocaleString() : 'Unknown',
          parentNotebook: section.parentNotebook || 'Not available',
          oneNoteWebUrl: section.links?.oneNoteWebUrl?.href || 'Not available'
        }));

        return {
          content: [
            {
              type: "text",
              text: JSON.stringify(formattedSections, null, 2)
            }
          ]
        };
      } catch (error) {
        return {
          content: [
            {
              type: "text",
              text: `Error listing sections: ${error instanceof Error ? error.message : String(error)}`
            }
          ],
          isError: true
        };
      }
    }
  );

  server.tool(
    "createSection",
    "Creates a new section in a notebook",
    CreateSectionSchema.shape,
    async (params = {}) => {
      try {
        const section = await graphClient.createSection(params);
        
        return {
          content: [
            {
              type: "text",
              text: JSON.stringify(section, null, 2)
            }
          ]
        };
      } catch (error) {
        return {
          content: [
            {
              type: "text",
              text: `Error creating section: ${error instanceof Error ? error.message : String(error)}`
            }
          ],
          isError: true
        };
      }
    }
  );

  server.tool(
    "getSection",
    "Gets details of a specific section",
    {
      sectionId: z.string().describe("ID of the section to retrieve")
    },
    async (params) => {
      try {
        const section = await graphClient.getSection(params.sectionId);
        
        return {
          content: [
            {
              type: "text",
              text: JSON.stringify(section, null, 2)
            }
          ]
        };
      } catch (error) {
        return {
          content: [
            {
              type: "text",
              text: `Error getting section: ${error instanceof Error ? error.message : String(error)}`
            }
          ],
          isError: true
        };
      }
    }
  );

  server.tool(
    "deleteSection",
    "Deletes a section",
    {
      sectionId: z.string().describe("ID of the section to delete")
    },
    async (params) => {
      try {
        await graphClient.deleteSection(params.sectionId);
        
        return {
          content: [
            {
              type: "text",
              text: `Section ${params.sectionId} successfully deleted`
            }
          ]
        };
      } catch (error) {
        return {
          content: [
            {
              type: "text",
              text: `Error deleting section: ${error instanceof Error ? error.message : String(error)}`
            }
          ],
          isError: true
        };
      }
    }
  );

  // ============= Page Tools =============

  server.tool(
    "listPages",
    "Lists pages in a section",
    ListPagesQuerySchema.shape,
    async (params = {}) => {
      try {
        const pages = await graphClient.listPages(params);

        const formattedPages = pages.map(page => ({
          id: page.id,
          title: page.title || 'Untitled',
          createdDateTime: page.createdDateTime ? new Date(page.createdDateTime).toLocaleString() : 'Unknown',
          lastModifiedDateTime: page.lastModifiedDateTime ? new Date(page.lastModifiedDateTime).toLocaleString() : 'Unknown',
          level: page.level || 0,
          order: page.order || 0,
          parentSection: page.parentSection || 'Not available',
          oneNoteWebUrl: page.links?.oneNoteWebUrl?.href || 'Not available',
          content: page.content || (params.includeContent ? 'Content not available' : 'Not requested')
        }));

        return {
          content: [
            {
              type: "text",
              text: JSON.stringify(formattedPages, null, 2)
            }
          ]
        };
      } catch (error) {
        return {
          content: [
            {
              type: "text",
              text: `Error listing pages: ${error instanceof Error ? error.message : String(error)}`
            }
          ],
          isError: true
        };
      }
    }
  );

  server.tool(
    "createPage",
    "Creates a new page in a section",
    CreatePageSchema.shape,
    async (params = {}) => {
      try {
        const page = await graphClient.createPage(params);
        
        return {
          content: [
            {
              type: "text",
              text: JSON.stringify(page, null, 2)
            }
          ]
        };
      } catch (error) {
        return {
          content: [
            {
              type: "text",
              text: `Error creating page: ${error instanceof Error ? error.message : String(error)}`
            }
          ],
          isError: true
        };
      }
    }
  );

  server.tool(
    "getPage",
    "Gets details of a specific page",
    {
      pageId: z.string().describe("ID of the page to retrieve")
    },
    async (params) => {
      try {
        const page = await graphClient.getPage(params.pageId);
        
        return {
          content: [
            {
              type: "text",
              text: JSON.stringify(page, null, 2)
            }
          ]
        };
      } catch (error) {
        return {
          content: [
            {
              type: "text",
              text: `Error getting page: ${error instanceof Error ? error.message : String(error)}`
            }
          ],
          isError: true
        };
      }
    }
  );

  server.tool(
    "getPageContent",
    "Gets the HTML content of a page",
    GetPageContentSchema.shape,
    async (params) => {
      try {
        const content = await graphClient.getPageContent({
          pageId: params.pageId,
          includeIDs: params.includeIDs ?? false
        });
        
        return {
          content: [
            {
              type: "text",
              text: content
            }
          ]
        };
      } catch (error) {
        return {
          content: [
            {
              type: "text",
              text: `Error getting page content: ${error instanceof Error ? error.message : String(error)}`
            }
          ],
          isError: true
        };
      }
    }
  );

  server.tool(
    "updatePage",
    "Updates the content of a page",
    UpdatePageSchema.shape,
    async (params = {}) => {
      try {
        await graphClient.updatePage(params);
        
        return {
          content: [
            {
              type: "text",
              text: `Page ${params.pageId} successfully updated`
            }
          ]
        };
      } catch (error) {
        return {
          content: [
            {
              type: "text",
              text: `Error updating page: ${error instanceof Error ? error.message : String(error)}`
            }
          ],
          isError: true
        };
      }
    }
  );

  server.tool(
    "deletePage",
    "Deletes a page",
    {
      pageId: z.string().describe("ID of the page to delete")
    },
    async (params) => {
      try {
        await graphClient.deletePage(params.pageId);
        
        return {
          content: [
            {
              type: "text",
              text: `Page ${params.pageId} successfully deleted`
            }
          ]
        };
      } catch (error) {
        return {
          content: [
            {
              type: "text",
              text: `Error deleting page: ${error instanceof Error ? error.message : String(error)}`
            }
          ],
          isError: true
        };
      }
    }
  );

  server.tool(
    "copyPage",
    "Copies a page to another section",
    CopyPageSchema.shape,
    async (params = {}) => {
      try {
        const copiedPage = await graphClient.copyPage(params);
        
        return {
          content: [
            {
              type: "text",
              text: JSON.stringify(copiedPage, null, 2)
            }
          ]
        };
      } catch (error) {
        return {
          content: [
            {
              type: "text",
              text: `Error copying page: ${error instanceof Error ? error.message : String(error)}`
            }
          ],
          isError: true
        };
      }
    }
  );

  server.tool(
    "searchPages",
    "Searches for pages containing specific text",
    SearchPagesQuerySchema.shape,
    async (params = {}) => {
      try {
        const pages = await graphClient.searchPages(params);

        const formattedPages = pages.map(page => ({
          id: page.id,
          title: page.title || 'Untitled',
          createdDateTime: page.createdDateTime ? new Date(page.createdDateTime).toLocaleString() : 'Unknown',
          lastModifiedDateTime: page.lastModifiedDateTime ? new Date(page.lastModifiedDateTime).toLocaleString() : 'Unknown',
          parentSection: page.parentSection || 'Not available',
          oneNoteWebUrl: page.links?.oneNoteWebUrl?.href || 'Not available'
        }));

        return {
          content: [
            {
              type: "text",
              text: JSON.stringify(formattedPages, null, 2)
            }
          ]
        };
      } catch (error) {
        return {
          content: [
            {
              type: "text",
              text: `Error searching pages: ${error instanceof Error ? error.message : String(error)}`
            }
          ],
          isError: true
        };
      }
    }
  );

  // ============= Resources =============

  server.resource(
    "notebooks",
    "https://graph.microsoft.com/v1.0/me/onenote/notebooks",
    async (uri, _extra) => {
      const notebooks = await graphClient.listNotebooks({});
      const jsonData = JSON.stringify(notebooks);
      
      return {
        contents: [
          {
            uri: uri.toString(),
            text: jsonData,
            mimeType: "application/json"
          }
        ],
        _meta: {}
      };
    }
  );

  server.resource(
    "sections",
    "https://graph.microsoft.com/v1.0/me/onenote/sections",
    async (uri, _extra) => {
      const sections = await graphClient.listSections({});
      const jsonData = JSON.stringify(sections);
      
      return {
        contents: [
          {
            uri: uri.toString(),
            text: jsonData,
            mimeType: "application/json"
          }
        ],
        _meta: {}
      };
    }
  );

  server.resource(
    "pages",
    "https://graph.microsoft.com/v1.0/me/onenote/pages",
    async (uri, _extra) => {
      const pages = await graphClient.listPages({ includeContent: false });
      const jsonData = JSON.stringify(pages);
      
      return {
        contents: [
          {
            uri: uri.toString(),
            text: jsonData,
            mimeType: "application/json"
          }
        ],
        _meta: {}
      };
    }
  );

  server.resource(
    "default-notebook",
    "https://graph.microsoft.com/v1.0/me/onenote/notebooks/default",
    async (uri, _extra) => {
      const defaultNotebook = await graphClient.getDefaultNotebook();
      
      if (!defaultNotebook) {
        return {
          contents: [
            {
              uri: uri.toString(),
              text: JSON.stringify({ error: "No default notebook found or configured" }),
              mimeType: "application/json"
            }
          ],
          _meta: {}
        };
      }
      
      const jsonData = JSON.stringify(defaultNotebook);
      
      return {
        contents: [
          {
            uri: uri.toString(),
            text: jsonData,
            mimeType: "application/json"
          }
        ],
        _meta: {}
      };
    }
  );

  server.resource(
    "default-section",
    "https://graph.microsoft.com/v1.0/me/onenote/sections/default",
    async (uri, _extra) => {
      const defaultSection = await graphClient.getDefaultSection();
      
      if (!defaultSection) {
        return {
          contents: [
            {
              uri: uri.toString(),
              text: JSON.stringify({ error: "No default section found or configured" }),
              mimeType: "application/json"
            }
          ],
          _meta: {}
        };
      }
      
      const jsonData = JSON.stringify(defaultSection);
      
      return {
        contents: [
          {
            uri: uri.toString(),
            text: jsonData,
            mimeType: "application/json"
          }
        ],
        _meta: {}
      };
    }
  );

  server.prompt(
    "onenote-create-note-prompt",
    "A prompt to create a new note in OneNote with structured content.",
    { param: z.string().optional().describe("Not used") },
    async () => {
      return {
        messages: []
      };
    }
  );

  return server;
}
import { Client } from '@microsoft/microsoft-graph-client';
import 'isomorphic-fetch';
import { getAccessToken, isAuthenticated, acquireToken } from './auth.js';
import { 
  Notebook,
  CreateNotebookParams,
  ListNotebooksQuery,
  Section,
  CreateSectionParams,
  ListSectionsQuery,
  Page,
  CreatePageParams,
  UpdatePageParams,
  ListPagesQuery,
  SearchPagesQuery,
  CopyPageParams,
  GetPageContentParams
} from './types.js';

// Define a simple function provider
const msalAuthProvider = async (done: (error: any, accessToken: string | null) => void) => {
  try {
    const token = await getAccessToken();
    done(null, token);
  } catch (error) {
    done(error, null);
  }
};

/**
 * Microsoft Graph client wrapper for OneNote
 */
export class GraphClient {
  private client: Client;
  private defaultNotebook: string | null = null;
  private defaultSection: string | null = null;

  constructor() {
    this.client = Client.init({
      authProvider: msalAuthProvider,
    });
    
    // Initialize defaults from environment variables
    this.defaultNotebook = process.env.ONENOTE_DEFAULT_NOTEBOOK || null;
    this.defaultSection = process.env.ONENOTE_DEFAULT_SECTION || null;
  }

  /**
   * Ensure the user is authenticated before calling Graph API
   */
  private async ensureAuthenticated(): Promise<void> {
    const authenticated = await isAuthenticated();
    if (!authenticated) {
      await acquireToken();
    }
  }

  /**
   * Get default notebook ID, either from environment or by finding default notebook
   */
  private async getDefaultNotebookId(): Promise<string | null> {
    if (this.defaultNotebook) {
      // Check if it's an ID or name
      if (this.defaultNotebook.length > 30) {
        return this.defaultNotebook; // Assume it's an ID
      }
      
      // Search for notebook by name
      const notebooks = await this.listNotebooks({ filter: `displayName eq '${this.defaultNotebook}'` });
      if (notebooks.length > 0) {
        return notebooks[0].id;
      }
    }
    
    // Find default notebook
    const notebooks = await this.listNotebooks({});
    const defaultNotebook = notebooks.find(nb => nb.isDefault);
    return defaultNotebook?.id || null;
  }

  /**
   * Get default section ID, either from environment or by finding default section
   */
  private async getDefaultSectionId(notebookId?: string): Promise<string | null> {
    if (this.defaultSection) {
      // Check if it's an ID or name
      if (this.defaultSection.length > 30) {
        return this.defaultSection; // Assume it's an ID
      }
      
      // Search for section by name
      const targetNotebookId = notebookId || await this.getDefaultNotebookId();
      if (targetNotebookId) {
        const sections = await this.listSections({ notebookId: targetNotebookId, filter: `displayName eq '${this.defaultSection}'` });
        if (sections.length > 0) {
          return sections[0].id;
        }
      }
    }
    
    // Find first section in the notebook
    const targetNotebookId = notebookId || await this.getDefaultNotebookId();
    if (targetNotebookId) {
      const sections = await this.listSections({ notebookId: targetNotebookId, top: 1 });
      return sections.length > 0 ? sections[0].id : null;
    }
    
    return null;
  }

  /**
   * Get default notebook (public method for resources)
   */
  async getDefaultNotebook(): Promise<Notebook | null> {
    const notebookId = await this.getDefaultNotebookId();
    if (!notebookId) return null;
    
    try {
      return await this.getNotebook(notebookId);
    } catch (error) {
      return null;
    }
  }

  /**
   * Get default section (public method for resources)
   */
  async getDefaultSection(): Promise<Section | null> {
    const notebookId = await this.getDefaultNotebookId();
    const sectionId = await this.getDefaultSectionId(notebookId || undefined);
    if (!sectionId) return null;
    
    try {
      return await this.getSection(sectionId);
    } catch (error) {
      return null;
    }
  }

  // ============= Notebook Methods =============

  /**
   * List notebooks for the current user
   */
  async listNotebooks(query: ListNotebooksQuery): Promise<Notebook[]> {
    await this.ensureAuthenticated();

    let endpoint = '/me/onenote/notebooks';
    const queryParams = new URLSearchParams();

    // Add query parameters if provided
    if (query.filter) {
      queryParams.append('$filter', query.filter);
    }

    if (query.top) {
      queryParams.append('$top', query.top.toString());
    }

    if (query.orderBy) {
      queryParams.append('$orderby', query.orderBy);
    }

    if (query.select) {
      queryParams.append('$select', query.select);
    }

    // Add query string to endpoint if we have parameters
    if (queryParams.toString()) {
      endpoint += `?${queryParams.toString()}`;
    }

    const response = await this.client.api(endpoint).get();
    return response.value;
  }

  /**
   * Create a new notebook
   */
  async createNotebook(notebookData: CreateNotebookParams): Promise<Notebook> {
    await this.ensureAuthenticated();

    const response = await this.client.api('/me/onenote/notebooks').post(notebookData);
    return response;
  }

  /**
   * Get a single notebook by ID
   */
  async getNotebook(notebookId: string): Promise<Notebook> {
    await this.ensureAuthenticated();

    const response = await this.client.api(`/me/onenote/notebooks/${notebookId}`).get();
    return response;
  }

  /**
   * Delete a notebook
   */
  async deleteNotebook(notebookId: string): Promise<void> {
    await this.ensureAuthenticated();

    await this.client.api(`/me/onenote/notebooks/${notebookId}`).delete();
  }

  // ============= Section Methods =============

  /**
   * List sections in a notebook
   */
  async listSections(query: ListSectionsQuery): Promise<Section[]> {
    await this.ensureAuthenticated();

    const notebookId = query.notebookId || await this.getDefaultNotebookId();
    if (!notebookId) {
      throw new Error('No notebook ID provided and no default notebook found');
    }

    let endpoint = `/me/onenote/notebooks/${notebookId}/sections`;
    const queryParams = new URLSearchParams();

    // Add query parameters if provided
    if (query.filter) {
      queryParams.append('$filter', query.filter);
    }

    if (query.top) {
      queryParams.append('$top', query.top.toString());
    }

    if (query.orderBy) {
      queryParams.append('$orderby', query.orderBy);
    }

    if (query.select) {
      queryParams.append('$select', query.select);
    }

    // Add query string to endpoint if we have parameters
    if (queryParams.toString()) {
      endpoint += `?${queryParams.toString()}`;
    }

    const response = await this.client.api(endpoint).get();
    return response.value;
  }

  /**
   * Create a new section
   */
  async createSection(sectionData: CreateSectionParams): Promise<Section> {
    await this.ensureAuthenticated();

    const notebookId = sectionData.notebookId || await this.getDefaultNotebookId();
    if (!notebookId) {
      throw new Error('No notebook ID provided and no default notebook found');
    }

    const response = await this.client.api(`/me/onenote/notebooks/${notebookId}/sections`).post({
      displayName: sectionData.displayName
    });
    return response;
  }

  /**
   * Get a single section by ID
   */
  async getSection(sectionId: string): Promise<Section> {
    await this.ensureAuthenticated();

    const response = await this.client.api(`/me/onenote/sections/${sectionId}`).get();
    return response;
  }

  /**
   * Delete a section
   */
  async deleteSection(sectionId: string): Promise<void> {
    await this.ensureAuthenticated();

    await this.client.api(`/me/onenote/sections/${sectionId}`).delete();
  }

  // ============= Page Methods =============

  /**
   * List pages in a section
   */
  async listPages(query: ListPagesQuery): Promise<Page[]> {
    await this.ensureAuthenticated();

    let endpoint: string;
    
    if (query.sectionId) {
      endpoint = `/me/onenote/sections/${query.sectionId}/pages`;
    } else {
      const notebookId = query.notebookId || await this.getDefaultNotebookId();
      const sectionId = await this.getDefaultSectionId(notebookId || undefined);
      
      if (!sectionId) {
        throw new Error('No section ID provided and no default section found');
      }
      
      endpoint = `/me/onenote/sections/${sectionId}/pages`;
    }

    const queryParams = new URLSearchParams();

    // Add query parameters if provided
    if (query.filter) {
      queryParams.append('$filter', query.filter);
    }

    if (query.top) {
      queryParams.append('$top', query.top.toString());
    }

    if (query.orderBy) {
      queryParams.append('$orderby', query.orderBy);
    }

    if (query.select) {
      queryParams.append('$select', query.select);
    }

    // Add query string to endpoint if we have parameters
    if (queryParams.toString()) {
      endpoint += `?${queryParams.toString()}`;
    }

    const response = await this.client.api(endpoint).get();
    const pages = response.value;

    // If content is requested, fetch content for each page
    if (query.includeContent) {
      for (const page of pages) {
        try {
          page.content = await this.getPageContent({ pageId: page.id, includeIDs: false });
        } catch (error) {
          // If content fetch fails, continue without content
          page.content = null;
        }
      }
    }

    return pages;
  }

  /**
   * Create a new page
   */
  async createPage(pageData: CreatePageParams): Promise<Page> {
    await this.ensureAuthenticated();

    let sectionId: string | undefined = pageData.sectionId;
    
    if (!sectionId) {
      const notebookId = pageData.notebookId || await this.getDefaultNotebookId();
      sectionId = await this.getDefaultSectionId(notebookId || undefined) || undefined;
    }

    if (!sectionId) {
      throw new Error('No section ID provided and no default section found');
    }

    const htmlContent = `<!DOCTYPE html>
<html>
<head>
    <title>${pageData.title}</title>
    <meta name="created" content="${new Date().toISOString()}" />
</head>
<body>
    ${pageData.content}
</body>
</html>`;

    const response = await this.client.api(`/me/onenote/sections/${sectionId}/pages`)
      .header('Content-Type', 'text/html')
      .post(htmlContent);
    
    return response;
  }

  /**
   * Get a single page by ID
   */
  async getPage(pageId: string): Promise<Page> {
    await this.ensureAuthenticated();

    const response = await this.client.api(`/me/onenote/pages/${pageId}`).get();
    return response;
  }

  /**
   * Get page content
   */
  async getPageContent(params: GetPageContentParams): Promise<string> {
    await this.ensureAuthenticated();

    let endpoint = `/me/onenote/pages/${params.pageId}/content`;
    
    if (params.includeIDs) {
      endpoint += '?includeIDs=true';
    }

    try {
      // OneNote content endpoint returns HTML directly, so we need to handle it differently
      // First try with explicit Accept header
      const response = await this.client.api(endpoint)
        .header('Accept', 'text/html')
        .get();
      
      // Ensure we return a string
      if (typeof response === 'string') {
        return response;
      }
      
      // If response is a buffer, convert to string
      if (Buffer.isBuffer(response)) {
        return response.toString('utf8');
      }
      
      // If response is an object, try different properties
      if (response && typeof response === 'object') {
        // Check common response properties
        if (response.data) {
          return typeof response.data === 'string' ? response.data : String(response.data);
        }
        
        if (response.value) {
          return typeof response.value === 'string' ? response.value : String(response.value);
        }
        
        if (response.content) {
          return typeof response.content === 'string' ? response.content : String(response.content);
        }
        
        // If it's an empty object, try alternative approach with direct fetch
        if (Object.keys(response).length === 0) {
          return await this.getPageContentFallback(endpoint);
        }
        
        // Try to stringify the object as last resort
        return JSON.stringify(response);
      }
      
      // Fallback: convert whatever we got to string
      return String(response || '');
      
    } catch (error) {
      if (error instanceof Error) {
        throw new Error(`Failed to retrieve page content: ${error.message}`);
      }
      throw new Error('Failed to retrieve page content: Unknown error');
    }
  }

  /**
   * Fallback method to get page content using direct fetch
   */
  private async getPageContentFallback(endpoint: string): Promise<string> {
    try {
      const token = await getAccessToken();
      const url = `https://graph.microsoft.com/v1.0${endpoint}`;
      
      const response = await fetch(url, {
        method: 'GET',
        headers: {
          'Authorization': `Bearer ${token}`,
          'Accept': 'text/html,application/xhtml+xml,*/*'
        }
      });

      if (!response.ok) {
        throw new Error(`HTTP ${response.status}: ${response.statusText}`);
      }

      const contentType = response.headers.get('content-type');
      
      if (contentType && contentType.includes('text/html')) {
        return await response.text();
      } else {
        // If it's not HTML, try to get the text anyway
        const text = await response.text();
        return text || 'No content available';
      }
    } catch (error) {
      throw new Error(`Fallback content fetch failed: ${error instanceof Error ? error.message : String(error)}`);
    }
  }

  /**
   * Update page content
   */
  async updatePage(params: UpdatePageParams): Promise<void> {
    await this.ensureAuthenticated();

    // OneNote uses PATCH with JSON patch format for updates
    const patchData = [
      {
        target: 'body',
        action: 'replace',
        content: params.content
      }
    ];

    await this.client.api(`/me/onenote/pages/${params.pageId}/content`)
      .header('Content-Type', 'application/json')
      .patch(patchData);
  }

  /**
   * Delete a page
   */
  async deletePage(pageId: string): Promise<void> {
    await this.ensureAuthenticated();

    await this.client.api(`/me/onenote/pages/${pageId}`).delete();
  }

  /**
   * Copy a page to another section
   */
  async copyPage(params: CopyPageParams): Promise<Page> {
    await this.ensureAuthenticated();

    const postData = {
      groupId: params.targetSectionId
    };

    const response = await this.client.api(`/me/onenote/pages/${params.pageId}/copyToSection`)
      .post(postData);
    
    return response;
  }

  /**
   * Search pages
   */
  async searchPages(query: SearchPagesQuery): Promise<Page[]> {
    await this.ensureAuthenticated();

    let endpoint = '/me/onenote/pages';
    const queryParams = new URLSearchParams();

    // Add search parameter
    queryParams.append('$search', query.searchTerm);

    // Add filter for notebook/section if specified
    if (query.notebookId && query.sectionId) {
      queryParams.append('$filter', `parentSection/id eq '${query.sectionId}'`);
    } else if (query.notebookId) {
      queryParams.append('$filter', `parentNotebook/id eq '${query.notebookId}'`);
    } else if (query.sectionId) {
      queryParams.append('$filter', `parentSection/id eq '${query.sectionId}'`);
    }

    if (query.top) {
      queryParams.append('$top', query.top.toString());
    }

    if (query.select) {
      queryParams.append('$select', query.select);
    }

    endpoint += `?${queryParams.toString()}`;

    const response = await this.client.api(endpoint).get();
    return response.value;
  }
}

// Export a singleton instance
export const graphClient = new GraphClient();
import { z } from "zod";

// OneNote Notebook Schema
export const NotebookSchema = z.object({
  id: z.string(),
  displayName: z.string(),
  createdDateTime: z.string().optional(),
  lastModifiedDateTime: z.string().optional(),
  isDefault: z.boolean().optional(),
  userRole: z.enum(["Owner", "Contributor", "Reader"]).optional(),
  isShared: z.boolean().optional(),
  sectionsUrl: z.string().optional(),
  sectionGroupsUrl: z.string().optional(),
  links: z.object({
    oneNoteClientUrl: z.object({
      href: z.string()
    }).optional(),
    oneNoteWebUrl: z.object({
      href: z.string()
    }).optional()
  }).optional()
});

export type Notebook = z.infer<typeof NotebookSchema>;

// Schema for creating notebooks
export const CreateNotebookSchema = z.object({
  displayName: z.string().describe("The name of the notebook")
});

export type CreateNotebookParams = z.infer<typeof CreateNotebookSchema>;

// OneNote Section Schema
export const SectionSchema = z.object({
  id: z.string(),
  displayName: z.string(),
  createdDateTime: z.string().optional(),
  lastModifiedDateTime: z.string().optional(),
  isDefault: z.boolean().optional(),
  pagesUrl: z.string().optional(),
  parentNotebook: z.object({
    id: z.string(),
    displayName: z.string().optional()
  }).optional(),
  links: z.object({
    oneNoteClientUrl: z.object({
      href: z.string()
    }).optional(),
    oneNoteWebUrl: z.object({
      href: z.string()
    }).optional()
  }).optional()
});

export type Section = z.infer<typeof SectionSchema>;

// Schema for creating sections
export const CreateSectionSchema = z.object({
  displayName: z.string().describe("The name of the section"),
  notebookId: z.string().optional().describe("The ID of the notebook to create the section in. If not provided, uses default notebook")
});

export type CreateSectionParams = z.infer<typeof CreateSectionSchema>;

// OneNote Page Schema
export const PageSchema = z.object({
  id: z.string(),
  title: z.string().optional(),
  createdDateTime: z.string().optional(),
  lastModifiedDateTime: z.string().optional(),
  level: z.number().optional(),
  order: z.number().optional(),
  contentUrl: z.string().optional(),
  content: z.string().optional(),
  parentSection: z.object({
    id: z.string(),
    displayName: z.string().optional()
  }).optional(),
  links: z.object({
    oneNoteClientUrl: z.object({
      href: z.string()
    }).optional(),
    oneNoteWebUrl: z.object({
      href: z.string()
    }).optional()
  }).optional()
});

export type Page = z.infer<typeof PageSchema>;

// Schema for creating pages
export const CreatePageSchema = z.object({
  title: z.string().describe("The title of the page"),
  content: z.string().describe("HTML content for the page"),
  sectionId: z.string().optional().describe("The ID of the section to create the page in. If not provided, uses default section"),
  notebookId: z.string().optional().describe("The ID of the notebook (used when sectionId is not provided)")
});

export type CreatePageParams = z.infer<typeof CreatePageSchema>;

// Schema for updating pages
export const UpdatePageSchema = z.object({
  pageId: z.string().describe("The ID of the page to update"),
  content: z.string().describe("New HTML content for the page")
});

export type UpdatePageParams = z.infer<typeof UpdatePageSchema>;

// Schema for listing notebooks
export const ListNotebooksQuerySchema = z.object({
  top: z.number().int().positive().optional().describe("Maximum number of notebooks to return"),
  filter: z.string().optional().describe("Filter expression for notebooks"),
  orderBy: z.string().optional().describe("Property to order notebooks by"),
  select: z.string().optional().describe("Properties to include in the response")
});

export type ListNotebooksQuery = z.infer<typeof ListNotebooksQuerySchema>;

// Schema for listing sections
export const ListSectionsQuerySchema = z.object({
  notebookId: z.string().optional().describe("The ID of the notebook to list sections from. If not provided, uses default notebook"),
  top: z.number().int().positive().optional().describe("Maximum number of sections to return"),
  filter: z.string().optional().describe("Filter expression for sections"),
  orderBy: z.string().optional().describe("Property to order sections by"),
  select: z.string().optional().describe("Properties to include in the response")
});

export type ListSectionsQuery = z.infer<typeof ListSectionsQuerySchema>;

// Schema for listing pages
export const ListPagesQuerySchema = z.object({
  sectionId: z.string().optional().describe("The ID of the section to list pages from. If not provided, uses default section"),
  notebookId: z.string().optional().describe("The ID of the notebook (used when sectionId is not provided)"),
  top: z.number().int().positive().optional().describe("Maximum number of pages to return"),
  filter: z.string().optional().describe("Filter expression for pages"),
  orderBy: z.string().optional().describe("Property to order pages by"),
  select: z.string().optional().describe("Properties to include in the response"),
  includeContent: z.boolean().optional().default(false).describe("Whether to include page content in the response")
});

export type ListPagesQuery = z.infer<typeof ListPagesQuerySchema>;

// Schema for search queries
export const SearchPagesQuerySchema = z.object({
  searchTerm: z.string().describe("The search term to look for in pages"),
  notebookId: z.string().optional().describe("The ID of the notebook to search in. If not provided, searches all notebooks"),
  sectionId: z.string().optional().describe("The ID of the section to search in. If not provided, searches all sections"),
  top: z.number().int().positive().optional().describe("Maximum number of pages to return"),
  select: z.string().optional().describe("Properties to include in the response")
});

export type SearchPagesQuery = z.infer<typeof SearchPagesQuerySchema>;

// Schema for copying pages
export const CopyPageSchema = z.object({
  pageId: z.string().describe("The ID of the page to copy"),
  targetSectionId: z.string().describe("The ID of the section to copy the page to"),
  title: z.string().optional().describe("New title for the copied page. If not provided, uses original title with 'Copy of' prefix")
});

export type CopyPageParams = z.infer<typeof CopyPageSchema>;

// Schema for getting page content
export const GetPageContentSchema = z.object({
  pageId: z.string().describe("The ID of the page to get content for"),
  includeIDs: z.boolean().optional().default(false).describe("Whether to include element IDs in the content")
});

export type GetPageContentParams = z.infer<typeof GetPageContentSchema>;

// Schema for page hierarchy information
export const PageHierarchySchema = z.object({
  notebook: z.object({
    id: z.string(),
    displayName: z.string()
  }),
  section: z.object({
    id: z.string(),
    displayName: z.string()
  }),
  page: z.object({
    id: z.string(),
    title: z.string()
  })
});

export type PageHierarchy = z.infer<typeof PageHierarchySchema>;
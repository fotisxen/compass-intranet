export interface IEvent {
  date: string;
  title: string;
  initials: string;
  imageUrl?: string;
  /** SharePoint's smaller preview of the same picture, used if the full file can't be opened. */
  previewUrl?: string;
  url: string;
}

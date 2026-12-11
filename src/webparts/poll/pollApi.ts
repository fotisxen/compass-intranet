import { SPHttpClient, type SPHttpClientResponse } from '@microsoft/sp-http';
import { addItem, createList, ensureColumns, getList, listItemsUrl, renameTitleColumn, type IColumnDef, type IListInfo } from '../../shared/components/spListSetup';

/**
 * Polls live in two SharePoint lists the app creates itself (an owner adds the
 * web part to a page and presses the setup button):
 *
 *  - "Compass Polls": one row per poll — the question (Title), a description,
 *    the options (one per line), the closing date and what a voter sees after
 *    voting. The newest poll that hasn't closed is the one shown.
 *  - "Compass Poll Votes": one row per vote. Its Title is "<poll>-<user>" and
 *    must be unique, so SharePoint itself refuses a second vote.
 */
export const POLLS_LIST_TITLE = 'Compass Polls';
export const VOTES_LIST_TITLE = 'Compass Poll Votes';

export const AFTER_VOTE_THANKS = 'Thank you message';
export const AFTER_VOTE_RESULTS = 'Results';

export interface IPoll {
  id: number;
  question: string;
  description: string;
  options: string[];
  /** The last day votes are accepted (undefined = until the poll is removed). */
  closes?: Date;
  showResults: boolean;
}

export interface IPollVotes {
  /** Votes per option, in the options' order. */
  counts: number[];
  total: number;
  /** The option the current user chose, if they have voted. */
  mine?: number;
}

// Empty SharePoint fields arrive as null at runtime; every use below tolerates that.
interface IPollRow {
  Id: number;
  Title?: string;
  PollDescription?: string;
  PollOptions?: string;
  Closes?: string;
  AfterVote?: string;
}

interface IVoteRow {
  AuthorId: number;
  Choice: number;
}

const POLL_COLUMNS: IColumnDef[] = [
  { name: 'PollDescription', schemaXml: () => '<Field Type="Note" Name="PollDescription" StaticName="PollDescription" DisplayName="Description" NumLines="3" RichText="FALSE" />' },
  { name: 'PollOptions', schemaXml: () => '<Field Type="Note" Name="PollOptions" StaticName="PollOptions" DisplayName="Options (one per line)" NumLines="8" RichText="FALSE" Required="TRUE" />' },
  { name: 'Closes', schemaXml: () => '<Field Type="DateTime" Format="DateOnly" Name="Closes" StaticName="Closes" DisplayName="Closes on" />' },
  { name: 'AfterVote', schemaXml: () => `<Field Type="Choice" Name="AfterVote" StaticName="AfterVote" DisplayName="After voting show"><Default>${AFTER_VOTE_THANKS}</Default><CHOICES><CHOICE>${AFTER_VOTE_THANKS}</CHOICE><CHOICE>${AFTER_VOTE_RESULTS}</CHOICE></CHOICES></Field>` }
];

const VOTE_COLUMNS: IColumnDef[] = [
  { name: 'PollId', schemaXml: () => '<Field Type="Number" Name="PollId" StaticName="PollId" DisplayName="Poll" Decimals="0" Indexed="TRUE" />' },
  { name: 'Choice', schemaXml: () => '<Field Type="Number" Name="Choice" StaticName="Choice" DisplayName="Option number" Decimals="0" />' },
  { name: 'ChoiceText', schemaXml: () => '<Field Type="Text" Name="ChoiceText" StaticName="ChoiceText" DisplayName="Option" MaxLength="255" />' }
];

const WRITE_HEADERS = {
  Accept: 'application/json;odata=nometadata',
  'Content-Type': 'application/json;odata=verbose',
  'odata-version': ''
};

function listApi(siteUrl: string, listTitle: string): string {
  return `${siteUrl}/_api/web/lists/getbytitle('${listTitle}')`;
}

async function failIfNotOk(response: SPHttpClientResponse, what: string): Promise<void> {
  if (!response.ok) {
    throw new Error(`${what} failed (${response.status})`);
  }
}

function endOfDay(value: string): Date {
  const date = new Date(value);
  date.setHours(23, 59, 59, 999);
  return date;
}

function toPoll(row: IPollRow): IPoll {
  return {
    id: row.Id,
    question: (row.Title || '').trim(),
    description: (row.PollDescription || '').trim(),
    options: (row.PollOptions || '').split(/\r?\n/).map(o => o.trim()).filter(o => !!o),
    closes: row.Closes ? endOfDay(row.Closes) : undefined,
    showResults: row.AfterVote === AFTER_VOTE_RESULTS
  };
}

async function readPolls(client: SPHttpClient, siteUrl: string, top: number): Promise<SPHttpClientResponse> {
  const url = `${listItemsUrl(siteUrl, POLLS_LIST_TITLE)}?$select=Id,Title,PollDescription,PollOptions,Closes,AfterVote&$orderby=Id desc&$top=${top}`;
  return client.get(url, SPHttpClient.configurations.v1);
}

// A row without a question or with fewer than two options is not a poll yet.
function isPoll(poll: IPoll): boolean {
  return !!poll.question && poll.options.length >= 2;
}

/** The newest poll that is still open. 'missing' = the lists haven't been set up. */
export async function loadActivePoll(client: SPHttpClient, siteUrl: string): Promise<IPoll | 'missing' | undefined> {
  const response = await readPolls(client, siteUrl, 20);
  if (response.status === 404) {
    return 'missing';
  }
  await failIfNotOk(response, 'Reading the polls');
  const data: { value: IPollRow[] } = await response.json();
  const now = Date.now();
  return (data.value || [])
    .map(toPoll)
    .filter(p => isPoll(p) && (!p.closes || p.closes.getTime() >= now))[0];
}

export async function getCurrentUserId(client: SPHttpClient, siteUrl: string): Promise<number> {
  const response = await client.get(`${siteUrl}/_api/web/currentuser?$select=Id`, SPHttpClient.configurations.v1);
  await failIfNotOk(response, 'Reading the current user');
  const user: { Id: number } = await response.json();
  return user.Id;
}

export async function loadVotes(client: SPHttpClient, siteUrl: string, poll: IPoll, userId: number): Promise<IPollVotes> {
  const url = `${listItemsUrl(siteUrl, VOTES_LIST_TITLE)}?$select=AuthorId,Choice&$filter=PollId eq ${poll.id}&$orderby=Id&$top=5000`;
  const response = await client.get(url, SPHttpClient.configurations.v1);
  await failIfNotOk(response, 'Reading the votes');
  const data: { value: IVoteRow[] } = await response.json();

  const counts = poll.options.map(() => 0);
  const counted = new Set<number>();
  let mine: number | undefined;
  // One vote per person (the first one), even if extra rows were added by hand.
  for (const vote of data.value || []) {
    if (counted.has(vote.AuthorId) || vote.Choice < 0 || vote.Choice >= counts.length) {
      continue;
    }
    counted.add(vote.AuthorId);
    counts[vote.Choice]++;
    if (vote.AuthorId === userId) {
      mine = vote.Choice;
    }
  }
  return { counts, total: counted.size, mine };
}

export interface IPollResult {
  poll: IPoll;
  votes: IPollVotes;
}

/** The last 30 polls with their results: the one on show first, then newest first. */
export async function loadAllResults(client: SPHttpClient, siteUrl: string, currentPollId?: number): Promise<IPollResult[]> {
  const response = await readPolls(client, siteUrl, 30);
  await failIfNotOk(response, 'Reading the polls');
  const data: { value: IPollRow[] } = await response.json();
  const polls = (data.value || []).map(toPoll).filter(isPoll)
    .sort((a, b) => Number(b.id === currentPollId) - Number(a.id === currentPollId) || b.id - a.id);
  return Promise.all(polls.map(async poll => ({ poll, votes: await loadVotes(client, siteUrl, poll, 0) })));
}

export async function castVote(client: SPHttpClient, siteUrl: string, poll: IPoll, userId: number, choice: number): Promise<void> {
  const list = await getList(client, siteUrl, VOTES_LIST_TITLE);
  if (!list) {
    throw new Error('The votes list is missing');
  }
  await addItem(client, siteUrl, VOTES_LIST_TITLE, list.ListItemEntityTypeFullName, {
    Title: `${poll.id}-${userId}`,
    PollId: poll.id,
    Choice: choice,
    ChoiceText: poll.options[choice].slice(0, 255)
  });
}

async function ensureList(client: SPHttpClient, siteUrl: string, title: string, description: string, columns: IColumnDef[]): Promise<IListInfo> {
  const list = (await getList(client, siteUrl, title)) || (await createList(client, siteUrl, title, description));
  await ensureColumns(client, siteUrl, title, list.Id, columns);
  return list;
}

// Visitors can only read a site, so they are given the right to add their vote
// to the votes list (and to that list only).
async function letVisitorsVote(client: SPHttpClient, siteUrl: string): Promise<void> {
  const list = listApi(siteUrl, VOTES_LIST_TITLE);
  const post = async (url: string, what: string): Promise<void> => {
    await failIfNotOk(await client.post(url, SPHttpClient.configurations.v1, { headers: WRITE_HEADERS }), what);
  };
  const readId = async (url: string): Promise<number | undefined> => {
    const response = await client.get(url, SPHttpClient.configurations.v1);
    if (!response.ok) {
      return undefined;
    }
    const data: { Id?: number } = await response.json();
    return data.Id;
  };

  // Everyone reads all rows (needed to count results); people can only change their own.
  await failIfNotOk(await client.post(list, SPHttpClient.configurations.v1, {
    headers: { ...WRITE_HEADERS, 'X-HTTP-Method': 'MERGE', 'IF-MATCH': '*' },
    body: JSON.stringify({ __metadata: { type: 'SP.List' }, ReadSecurity: 1, WriteSecurity: 2 })
  }), 'Setting the votes list');

  const visitors = await readId(`${siteUrl}/_api/web/associatedvisitorgroup?$select=Id`);
  const contribute = await readId(`${siteUrl}/_api/web/roledefinitions/getbytype(3)?$select=Id`);
  if (visitors && contribute) {
    await post(`${list}/breakroleinheritance(copyRoleAssignments=true,clearSubscopes=true)`, 'Setting the votes list permissions');
    await post(`${list}/roleassignments/addroleassignment(principalid=${visitors},roledefid=${contribute})`, 'Letting visitors vote');
  }
}

/** Creates both lists. Safe to run again if it stopped half way. */
export async function setUpPollLists(client: SPHttpClient, siteUrl: string): Promise<void> {
  await ensureList(client, siteUrl, VOTES_LIST_TITLE, 'One row per vote on the intranet polls.', VOTE_COLUMNS);
  await failIfNotOk(await client.post(`${listApi(siteUrl, VOTES_LIST_TITLE)}/fields/getbytitle('Title')`, SPHttpClient.configurations.v1, {
    headers: { ...WRITE_HEADERS, 'X-HTTP-Method': 'MERGE', 'IF-MATCH': '*' },
    body: JSON.stringify({ __metadata: { type: 'SP.Field' }, Indexed: true, EnforceUniqueValues: true })
  }), 'Making each vote unique');
  await letVisitorsVote(client, siteUrl);

  // Last, so a half-finished setup still shows as "not set up".
  await ensureList(client, siteUrl, POLLS_LIST_TITLE, 'The intranet polls. The newest one that has not closed is shown on the home page.', POLL_COLUMNS);
  await renameTitleColumn(client, siteUrl, POLLS_LIST_TITLE, 'Question');
}

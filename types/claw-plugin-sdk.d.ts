/**
 * BetterBuddy 插件接口的类型声明，只用于编辑器补全和 `npm run check`。
 *
 * 运行时的 `@claw-company/plugin-sdk` 由平台提供，不需要、也不能用 npm 安装。
 * 这里只列出开发指南讲到的接口。没有列出的接口可能随平台升级改变，请不要使用。
 */
declare module '@claw-company/plugin-sdk' {
  export interface ClawPluginDefinition {
    /** 必须和 claw.plugin.json 里的 id 一致。 */
    id: string;
    /** 平台加载插件时调用一次，在这里登记工具和固定提示。 */
    register(api: ClawPluginApi): void | Promise<void>;
  }

  export function defineClawPlugin(plugin: ClawPluginDefinition): ClawPluginDefinition;

  export interface ClawPluginApi {
    /** 当前员工使用的配置。只能在 execute 里读取，在 register 里读不到。 */
    readonly pluginConfig?: Record<string, unknown>;
    readonly logger: PluginLogger;
    readonly runtime: PluginRuntime;
    registerTool(tool: AnyAgentTool): void;
    registerPromptContribution(contribution: PromptContributionRegistration): void;
  }

  export interface PluginLogger {
    info(message: string): void;
    warn(message: string): void;
    error(message: string): void;
  }

  export interface PluginRuntime {
    /** 本次工具调用的信息，只在 execute 执行期间有值。 */
    getCallContext(): ToolCallContext | undefined;
    /** 插件自己的键值存储，所有用户和员工共用一份，见开发指南第 11 节。 */
    readonly state: {
      get<T = unknown>(key: string): Promise<T | undefined>;
      set(key: string, value: unknown): Promise<void>;
      delete(key: string): Promise<void>;
      /** 读出旧值、算出新值再写回，同时调用多次也不会丢。 */
      update<T = unknown>(key: string, fn: (current: T | undefined) => T): Promise<T>;
    };
  }

  export interface AnyAgentTool {
    /** 工具名，只用小写字母、数字和下划线。同一个插件的工具用同一个词开头，避免和别的插件重名。 */
    name: string;
    /** 界面上显示的名称。 */
    alias?: string;
    /** 界面上的一句话说明。 */
    summary?: string;
    /** 给 AI 看的说明：做什么、什么时候用、返回什么。 */
    description: string;
    /** dangerous 表示会修改或删除数据，绑定后默认关闭，要在员工配置里单独打开。 */
    dangerLevel?: 'safe' | 'dangerous';
    /** 工具的风险说明，dangerLevel 为 dangerous 时填写。 */
    dangerWarning?: string;
    /** 参数的 JSON Schema，最外层必须是 object。 */
    parameters: Record<string, unknown>;
    /** 返回字符串、对象，或 { content, isError, details }。 */
    execute(toolCallId: string, args: Record<string, unknown>): Promise<unknown> | unknown;
  }

  export interface ToolCallContext {
    /** 当前员工的 ID。 */
    agentId: string;
    /** 当前对话的 ID。 */
    sessionId: string;
    /** 当前用户的平台账号 ID，查数据和判断权限只能用它。没有识别到用户时为 null 或 undefined。 */
    authenticatedUserId?: string | null;
    /** 发消息的人的 ID，和 authenticatedUserId 相同时，senderUsername 才是当前用户的登录名。 */
    senderId?: string;
    senderUsername?: string;
    /** 这次调用是不是定时任务触发的。 */
    triggeredByCron?: boolean;
    /** 用户点“停止”时触发，传给 fetch 等耗时操作。 */
    abortSignal?: AbortSignal;
    /** 从钉钉、Teams、飞书等渠道来的消息才有。名称只用来显示，不能用来判断身份。 */
    channel?: {
      type: string;
      sessionType?: 'dm' | 'group';
      conversationId: string;
      senderName?: string;
      groupName?: string;
    };
    /** 读写当前对话的工作区。 */
    endpointIo: PluginEndpointIo;
    /** 工作区在服务器上的目录，只在写二进制文件时使用，见开发指南第 9 节。 */
    workspaceDir?: string;
    /** 返回给 AI 的文件路径要加上这个前缀：云端工作区是 'files/'，云盘是空字符串。 */
    workspacePathPrefix?: '' | 'files/';
    /** 用 workspaceDir 写完文件后调用，文件才会出现在界面上。 */
    registerFile?: (absolutePath: string) => Promise<void>;
    /** 弹窗请用户确认。返回值的 decision 是 'allow' 或 'deny'；返回 null 表示当前没有办法弹窗。 */
    requestCheckpoint?: (request: {
      type: 'confirm';
      payload: { commandSummary: string; riskNote?: string };
    }) => Promise<Record<string, unknown> | null>;
  }

  export type PluginEndpointRef =
    | { type: 'session' }
    | { type: 'drive'; id: string }
    | { type: 'device'; id: string };

  export type PluginEndpointFileOpRequest =
    | { op: 'write'; path: string; content: string }
    | { op: 'read'; path: string; maxChars?: number }
    | { op: 'list'; path: string };

  export type PluginEndpointFileOpResult =
    | { ok: true; text: string; modelPath?: string }
    | { ok: false; error: string; code?: string };

  export interface PluginEndpointIo {
    fileOp(request: PluginEndpointFileOpRequest): Promise<PluginEndpointFileOpResult>;
    /** 当前工作区在哪里：session 是云端工作区，drive 是云盘，device 是用户自己的电脑。 */
    resolveDefaultEndpoint(): PluginEndpointRef;
  }

  export type PluginDeclarableFailureCategory =
    | 'auth'
    | 'permission'
    | 'rate_limited'
    | 'quota'
    | 'timeout'
    | 'unavailable'
    | 'bad_request'
    | 'internal';

  export interface ToolFailureReport {
    category?: PluginDeclarableFailureCategory;
    /** 可以不填。方便排查问题的错误码，只用大写字母、数字和下划线，例如 ORDER_LOCKED。 */
    code?: string;
    httpStatus?: number;
    /** 限流时，多少秒后可以再试。 */
    retryAfterSeconds?: number;
  }

  /** 生成工具返回值里的 details，和 isError: true 一起使用。 */
  export function toolFailureDetails(report: ToolFailureReport): Record<string, unknown>;

  export interface PromptContributionRegistration {
    /** 以插件 id 开头，例如 order-helper.rules。 */
    id: string;
    /** 插件只能使用 APPROVED_EXTENSION。 */
    placement: 'APPROVED_EXTENSION';
    /** 普通插件的工具只在工作模式里有，所以一般写 ['work']。 */
    supportedModes: readonly ('chat' | 'work')[];
    /** 内容固定不变时写 stable，会变化时写 dynamic。 */
    cacheClass: 'stable' | 'dynamic';
    /** 写 10 即可。 */
    priority: number;
    /** 这段提示的长度上限，每 4 个字算 1，超过时整段都不生效。 */
    maxTokens: number;
    render(): string | Promise<string>;
  }
}

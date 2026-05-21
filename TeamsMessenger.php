<?php

class TeamsMessenger
{
    private string $tenantId;
    private string $clientId;
    private string $clientSecret;
    private string $senderEmail;
    private string $senderPassword;

    /** Path to JSON file where the access token + expiry is cached */
    private string $tokenCacheFile;

    /** Path to JSON file where chat IDs per recipient are cached */
    private string $chatCacheFile;

    /** In-memory token cache — valid for lifetime of this instance */
    private ?string $accessToken = null;

    /** Cached /me profile (id, displayName, userPrincipalName) */
    private ?array $me = null;

    public function __construct(
        string $tenantId,
        string $clientId,
        string $clientSecret,
        string $senderEmail,
        string $senderPassword,
        string $tokenCacheFile = __DIR__ . '/teams_token_cache.json',
        string $chatCacheFile = __DIR__ . '/teams_chat_cache.json',
    ) {
        $this->tenantId       = $tenantId;
        $this->clientId       = $clientId;
        $this->clientSecret   = $clientSecret;
        $this->senderEmail    = $senderEmail;
        $this->senderPassword = $senderPassword;
        $this->tokenCacheFile = $tokenCacheFile;
        $this->chatCacheFile  = $chatCacheFile;
    }

    /**
     * Returns a valid access token.
     * Priority: in-memory → file cache → fresh ROPC request.
     * Token lifetime is typically 3600s; cache file is reused until 60s before expiry.
     */
    private function getAccessToken(): string
    {
        if ($this->accessToken) {
            return $this->accessToken;
        }

        if (file_exists($this->tokenCacheFile)) {
            $cached = json_decode(file_get_contents($this->tokenCacheFile), true);

            // Also restore cached /me profile so we don't need an extra API call
            if (!empty($cached['me'])) {
                $this->me = $cached['me'];
            }

            if ($cached && !empty($cached['access_token']) && !empty($cached['expires_at']) && $cached['expires_at'] > time() + 60) {
                $this->accessToken = $cached['access_token'];
                return $this->accessToken;
            }
        }

        $url = "https://login.microsoftonline.com/{$this->tenantId}/oauth2/v2.0/token";
        $body = http_build_query([
            'grant_type'    => 'password',
            'client_id'     => $this->clientId,
            'client_secret' => $this->clientSecret,
            'scope'         => 'https://graph.microsoft.com/.default',
            'username'      => $this->senderEmail,
            'password'      => $this->senderPassword,
        ]);

        $ch = curl_init($url);
        curl_setopt_array($ch, [
            CURLOPT_RETURNTRANSFER => true,
            CURLOPT_POST           => true,
            CURLOPT_POSTFIELDS     => $body,
            CURLOPT_HTTPHEADER     => ['Content-Type: application/x-www-form-urlencoded'],
        ]);

        $raw       = curl_exec($ch);
        $curlError = curl_error($ch);
        $httpCode  = curl_getinfo($ch, CURLINFO_HTTP_CODE);
        curl_close($ch);

        if ($raw === false) {
            throw new RuntimeException("cURL failed: {$curlError}");
        }

        $response = json_decode($raw, true);

        if (!isset($response['access_token'])) {
            throw new RuntimeException("Token error [{$httpCode}]: {$raw}");
        }

        $this->accessToken = $response['access_token'];

        // Fetch and cache /me alongside the token
        $me = $this->getMe();

        file_put_contents($this->tokenCacheFile, json_encode([
            'access_token' => $this->accessToken,
            'expires_at'   => time() + $response['expires_in'],
            'tenant_id'    => $this->tenantId,
            'me'           => $me,
        ], JSON_PRETTY_PRINT));

        return $this->accessToken;
    }

    /**
     * Returns the sender's own Graph profile.
     * Cached in $this->me after first call.
     */
    private function getMe(): array
    {
        if ($this->me) {
            return $this->me;
        }

        $me = $this->graphGet('/me');

        $this->me = [
            'id'                => $me['id'] ?? null,
            'displayName'       => $me['displayName'] ?? null,
            'userPrincipalName' => $me['userPrincipalName'] ?? null,
        ];

        return $this->me;
    }

    /**
     * Makes a GET request to the Microsoft Graph API.
     *
     * @param string $path   Graph endpoint path, e.g. '/me/chats'
     * @param array  $params Optional query parameters
     */
    private function graphGet(string $path, array $params = []): array
    {
        $token = $this->getAccessToken();

        $base = "https://graph.microsoft.com/v1.0" . $path;
        $url  = empty($params) ? $base : $base . '?' . http_build_query($params);

        $ch = curl_init($url);
        curl_setopt_array($ch, [
            CURLOPT_RETURNTRANSFER => true,
            CURLOPT_HTTPHEADER     => [
                "Authorization: Bearer {$token}",
                "Content-Type: application/json",
            ],
        ]);

        $raw       = curl_exec($ch);
        $curlError = curl_error($ch);
        $httpCode  = curl_getinfo($ch, CURLINFO_HTTP_CODE);
        curl_close($ch);

        if ($raw === false) {
            throw new RuntimeException("cURL failed: {$curlError}");
        }

        if ($httpCode >= 400) {
            throw new RuntimeException("Graph GET error [{$httpCode}]: {$raw}");
        }

        return json_decode($raw, true) ?? [];
    }

    /**
     * Makes a POST request to the Microsoft Graph API.
     *
     * @param string $path    Graph endpoint path, e.g. '/chats'
     * @param array  $payload Request body as associative array (JSON-encoded internally)
     */
    private function graphPost(string $path, array $payload): array
    {
        $token = $this->getAccessToken();

        $ch = curl_init("https://graph.microsoft.com/v1.0{$path}");
        curl_setopt_array($ch, [
            CURLOPT_RETURNTRANSFER => true,
            CURLOPT_POST           => true,
            CURLOPT_POSTFIELDS     => json_encode($payload),
            CURLOPT_HTTPHEADER     => [
                "Authorization: Bearer {$token}",
                "Content-Type: application/json",
            ],
        ]);

        $raw       = curl_exec($ch);
        $curlError = curl_error($ch);
        $httpCode  = curl_getinfo($ch, CURLINFO_HTTP_CODE);
        curl_close($ch);

        if ($raw === false) {
            throw new RuntimeException("cURL failed: {$curlError}");
        }

        if ($httpCode >= 400) {
            throw new RuntimeException("Graph POST error [{$httpCode}]: {$raw}");
        }

        return json_decode($raw, true) ?? [];
    }

    /**
     * Loads a JSON file into an array.
     * Returns empty array if file doesn't exist.
     */
    private function loadJsonFile(string $file): array
    {
        if (!file_exists($file)) {
            return [];
        }

        return json_decode(file_get_contents($file), true) ?? [];
    }

    /**
     * Saves an array as JSON to a file.
     */
    private function saveJsonFile(string $file, array $data): void
    {
        file_put_contents($file, json_encode($data));
    }

    /**
     * Returns the Teams chat ID for a 1:1 conversation with the recipient.
     * Chat IDs are cached in $chatCacheFile — POST /chats is only called once per recipient.
     * If the chat already exists on the tenant, Graph returns the existing one (idempotent).
     */
    private function getChatId(string $recipientEmail): string
    {
        $cache = $this->loadJsonFile($this->chatCacheFile);
        $key   = strtolower($recipientEmail);

        if (isset($cache[$key])) {
            return $cache[$key];
        }

        $chat = $this->graphPost('/chats', [
            'chatType' => 'oneOnOne',
            'members'  => [
                [
                    '@odata.type'     => '#microsoft.graph.aadUserConversationMember',
                    'roles'           => ['owner'],
                    'user@odata.bind' => "https://graph.microsoft.com/v1.0/users/{$this->senderEmail}",
                ],
                [
                    '@odata.type'     => '#microsoft.graph.aadUserConversationMember',
                    'roles'           => ['owner'],
                    'user@odata.bind' => "https://graph.microsoft.com/v1.0/users/{$recipientEmail}",
                ],
            ],
        ]);

        if (empty($chat['id'])) {
            throw new RuntimeException('Could not create or retrieve chat ID.');
        }

        $cache[$key] = $chat['id'];
        $this->saveJsonFile($this->chatCacheFile, $cache);

        return $chat['id'];
    }

    /**
     * Returns all chats the sender account is part of.
     * Expands lastMessagePreview and members, fetches up to 50 chats.
     */
    public function getAllChats(): array
    {
        $data = $this->graphGet('/me/chats', [
            '$expand' => 'lastMessagePreview,members',
            '$select' => 'id,topic,chatType,webUrl,viewpoint,lastMessagePreview',
            '$top'    => 50,
        ]);

        return $data['value'] ?? [];
    }

    /**
     * Returns the most recent messages from a specific chat.
     * Results are ordered newest-first.
     *
     * On 504 (Graph timeout — usually caused by large attachments or GIFs),
     * retries with $select to fetch only lightweight text fields,
     * which avoids Graph trying to resolve heavy attachment metadata.
     *
     * @param string $chatId Teams chat ID
     * @param int    $topN   Number of messages to fetch (default 10)
     */
    public function getChatMessages(string $chatId, int $topN = 10): array
    {
        try {
            $data = $this->graphGet("/chats/{$chatId}/messages", [
                '$top'     => $topN,
                '$orderby' => 'createdDateTime desc',
            ]);
        } catch (RuntimeException $e) {
            // 504 = Graph timed out, usually on chats with GIFs or large attachments
            // Retry with $select — fetches only fields we need, skips heavy attachment resolution
            if (str_contains($e->getMessage(), '[504]')) {
                $data = $this->graphGet("/chats/{$chatId}/messages", [
                    '$top'     => $topN,
                    '$orderby' => 'createdDateTime desc',
                    '$select'  => 'id,messageType,createdDateTime,from,body,reactions',
                ]);
            } else {
                throw $e;
            }
        }

        return $data['value'] ?? [];
    }

    /**
     * Normalizes the raw reactions array from a Graph message into a cleaner structure.
     */
    private function normalizeReactions(array $reactions): array
    {
        return array_map(function ($reaction) {
            return [
                'type'       => $reaction['reactionType'] ?? null,
                'name'       => $reaction['displayName'] ?? null,
                'created_at' => $reaction['createdDateTime'] ?? null,
                'user_id'    => $reaction['user']['user']['id'] ?? null,
                'user_name'  => $reaction['user']['user']['displayName'] ?? null,
                'user_type'  => $reaction['user']['user']['userIdentityType'] ?? null,
                'tenant_id'  => $reaction['user']['user']['tenantId'] ?? null,
            ];
        }, $reactions);
    }

    /**
     * Marks a chat as read for the sender account.
     * Called after processing new messages so the chat doesn't show up again on next poll.
     */
    private function markChatRead(string $chatId): void
    {
        $me = $this->getMe();

        if (empty($me['id'])) {
            throw new RuntimeException('Missing current user ID for markChatReadForUser.');
        }

        $this->graphPost("/chats/{$chatId}/markChatReadForUser", [
            'user' => [
                'id'       => $me['id'],
                'tenantId' => $this->tenantId,
            ],
        ]);
    }

    /**
     * Returns all new (unread) messages across all chats.
     *
     * Logic:
     * - Fetches all chats with lastMessagePreview and viewpoint (lastMessageReadDateTime)
     * - Skips chats where last message is not newer than last read timestamp
     * - For chats with new messages: fetches full message list, filters out:
     *     - Non-message types (system events etc.)
     *     - Messages sent by the sender itself
     *     - Messages older than lastMessageReadDateTime
     * - After processing, marks the chat as read
     * - Per-chat errors are caught and skipped so one bad chat doesn't abort the whole poll
     *
     * @param int $topN How many messages to fetch per chat (default 20)
     * @return array Grouped by chat: chat_id, from_name, from_email, messages[]
     */
    public function getNewMessages(int $topN = 20): array
    {
        $chats  = $this->getAllChats();
        $result = [];

        foreach ($chats as $chat) {
            $chatId = $chat['id'] ?? null;
            if (!$chatId) {
                continue;
            }

            // when sender last read this chat
            $lastReadAt = $chat['viewpoint']['lastMessageReadDateTime'] ?? null;

            // when last message was sent
            $lastPreviewAt = $chat['lastMessagePreview']['createdDateTime'] ?? null;

            if (!$lastPreviewAt) {
                continue;
            }

            // Skip if last message is already read
            if ($lastReadAt && strtotime($lastPreviewAt) <= strtotime($lastReadAt)) {
                continue;
            }

            try {
                $messages = $this->getChatMessages($chatId, $topN);
            } catch (RuntimeException $e) {
                // Skip this chat on persistent error — log if needed
                error_log("TeamsMessenger: skipping chat {$chatId}: " . $e->getMessage());
                continue;
            }

            if (empty($messages)) {
                continue;
            }

            // Reverse to process oldest-first (Graph returns newest-first)
            $messages    = array_reverse($messages);
            $newMessages = [];

            foreach ($messages as $msg) {
                // Skip system/event messages (topic changes, member additions etc.)
                if (($msg['messageType'] ?? '') !== 'message') {
                    continue;
                }

                $messageTime = $msg['createdDateTime'] ?? null;
                if (!$messageTime) {
                    continue;
                }

                // Skip messages older than or equal to last read timestamp
                if ($lastReadAt && strtotime($messageTime) <= strtotime($lastReadAt)) {
                    continue;
                }

                // Skip messages sent by the sender account itself
                if (strtolower($msg['from']['user']['userPrincipalName'] ?? '') === strtolower($this->senderEmail)) {
                    continue;
                }

                $newMessages[] = [
                    'id'         => $msg['id'] ?? null,
                    'from'       => $msg['from']['user']['displayName'] ?? 'unknown',
                    'from_email' => $msg['from']['user']['userPrincipalName'] ?? 'unknown',
                    'content'    => strip_tags($msg['body']['content'] ?? ''),
                    'timestamp'  => $messageTime,
                    'reactions'  => $this->normalizeReactions($msg['reactions'] ?? []),
                ];
            }

            if (empty($newMessages)) {
                continue;
            }

            // Get the other participant (not the sender) for display
            $otherMembers = array_filter(
                $chat['members'] ?? [],
                fn($m) => strtolower($m['email'] ?? '') !== strtolower($this->senderEmail)
            );

            $otherUser = array_values($otherMembers)[0] ?? null;

            $result[] = [
                'chat_id'         => $chatId,
                'from_name'       => $otherUser['displayName'] ?? 'unknown',
                'from_email'      => $otherUser['email'] ?? 'unknown',
                'last_read_at'    => $lastReadAt,
                'last_message_at' => $lastPreviewAt,
                'messages'        => $newMessages,
            ];

            // Mark as read so next poll doesn't return the same messages
            $this->markChatRead($chatId);
        }

        return $result;
    }

    /**
     * Sends a Teams message to a user.
     *
     * @param string $recipientEmail Target user's UPN / email
     * @param string $message        Plain text or HTML message body
     */
    public function sendMessage(string $recipientEmail, string $message): bool
    {
        $chatId = $this->getChatId($recipientEmail);

        $this->graphPost("/chats/{$chatId}/messages", [
            'body' => [
                'content' => $message,
            ],
        ]);

        return true;
    }
}

<?php
require("TeamsMessenger.php");

require("config.php");

$teams = new TeamsMessenger(
    tenantId:       tenantId,
    clientId:       clientId,
    clientSecret:   clientSecret,
    senderEmail:    senderEmail,
    senderPassword: senderPassword
);

// Read new messages
$newMessages = $teams->getNewMessages();

foreach ($newMessages as $chat) {
    echo "=== From: {$chat['from_name']} ({$chat['from_email']}) ===\n";
    foreach ($chat['messages'] as $msg) {
		echo "[{$msg['timestamp']}] {$msg['content']}\n";

		if (!empty($msg['reactions'])) {
			foreach ($msg['reactions'] as $reaction) {
				$label = $reaction['name'] ?? $reaction['type'] ?? 'reaction';
				$emoji = $reaction['type'] ?? '';
				$user  = $reaction['user_name'] ?? $reaction['user_id'] ?? 'unknown';
				echo "  - Reaction: {$emoji} {$label} by {$user}\n";
			}
		}
	}
    echo "\n";
}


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

// Send message
$teams->sendMessage('info@example.com', 'Hello from PHP!');
<?php

require("TeamsMessenger.php");
require("config.php");

$teams = new TeamsMessenger(
    tenantId:       tenantId,
    clientId:       clientId,
);

$teams->authenticateWithDeviceCode();

// Send message
$teams->sendMessage('info@example.com', 'Hello from PHP!');
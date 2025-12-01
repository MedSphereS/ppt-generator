<?php
$curl = curl_init();

// Prepare JSON data
$postData = json_encode(array(
    "json_url" => "https://cip.medsphere.net/kmpattach/word_doc/response_20251023100706_63758.json",
    "master_bg_url" => "https://cip.medsphere.net/kmpattach/Angular/master.png",
    "slide_bg_url" => "https://cip.medsphere.net/kmpattach/Angular/slide.png"
));

curl_setopt_array($curl, array(
    CURLOPT_URL => 'http://192.168.100.7:5000/generate-ppt',  // NO query params!
    CURLOPT_RETURNTRANSFER => true,
    CURLOPT_ENCODING => '',
    CURLOPT_MAXREDIRS => 10,
    CURLOPT_TIMEOUT => 300,  // 5 minutes timeout
    CURLOPT_FOLLOWLOCATION => true,
    CURLOPT_HTTP_VERSION => CURL_HTTP_VERSION_1_1,
    CURLOPT_CUSTOMREQUEST => 'POST',
    CURLOPT_POSTFIELDS => $postData,  // ADD JSON data here!
    CURLOPT_HTTPHEADER => array(
        'Content-Type: application/json'
    ),
));

$response = curl_exec($curl);
$httpCode = curl_getinfo($curl, CURLINFO_HTTP_CODE);

if (curl_errno($curl)) {
    echo 'Error: ' . curl_error($curl);
} else {
    if ($httpCode == 200) {
        // Save the PowerPoint file
        $filename = 'presentation_' . date('Ymd_His') . '.pptx';
        file_put_contents($filename, $response);
        echo "Success! File saved as: $filename";
    } else {
        echo "Error: HTTP $httpCode\n";
        echo "Response: " . $response;
    }
}

curl_close($curl);
?>
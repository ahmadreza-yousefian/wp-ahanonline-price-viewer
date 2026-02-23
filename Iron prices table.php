<?php
/**
 * Plugin Name: Iron Prices Table
 * Description: Displays price tables from the Ahan Online API (XLSX → HTML table) with automatic grouping by brand/factory.
 * Version: 1.2
 * Author: Ahmadreza
 */

if (!defined('ABSPATH')) {
    exit;
}

/**
 * ========= Editable Settings =========
 */
$ipt_brand_patterns = array(
    // Note: The keys are in English for code readability, but the values must remain in Farsi to match the source text.
    'Esfahan Steel Rebar' => array('ذوب‌آهن', 'ذوب آهن', 'ذوب'),
    'Mianeh Rebar'        => array('میانه'),
    'Zafar Bonab Rebar'     => array('ظفر', 'بناب'),
    'Fayco Rebar'         => array('فایکو'),
    'Saipa Rebar'         => array('سایپا'),
    'Arian Steel Rebar'   => array('آریان'),
    // Add more brands here
);

/**
 * Possible paths for autoload.php
 */
$ipt_possible_autoloads = array(
    ABSPATH . 'vendor/autoload.php',
    plugin_dir_path(__FILE__) . 'vendor/autoload.php',
);

$ipt_autoload_found = false;
foreach ($ipt_possible_autoloads as $ipt_path) {
    if (file_exists($ipt_path)) {
        require_once $ipt_path;
        $ipt_autoload_found = true;
        break;
    }
}

if (!$ipt_autoload_found) {
    add_action('admin_notices', function () {
        echo '<div style="padding:10px;border:1px solid #e00;background:#fff6f6;color:#900;">';
        echo '<strong>Iron Prices Table Plugin:</strong> <code>vendor/autoload.php</code> file not found. Please upload the <code>vendor</code> folder containing PhpSpreadsheet to the WordPress root directory or inside the plugin folder.';
        echo '</div>';
    });
}

/**
 * Shortcode: [prices type="10912"]
 */
function ipt_prices_shortcode($atts) {
    global $ipt_brand_patterns;

    if (!class_exists('\\PhpOffice\\PhpSpreadsheet\\IOFactory')) {
        return '<div style="padding:8px;border:1px solid #e00;background:#fff6f6;color:#900;">Error: PhpSpreadsheet library is not loaded.</div>';
    }

    $atts = shortcode_atts(array(
        'type' => '',
    ), $atts, 'prices');

    $type = sanitize_text_field($atts['type']);
    if (empty($type)) {
        return '<div style="padding:8px;border:1px solid #f0ad4e;background:#fff8e6;color:#8a6d3b;">Please enter the category ID: <code>[prices type="10912"]</code></div>';
    }

    $api_url = "https://api.ahanonline.com/product-types/export/" . rawurlencode($type) . "/false/";
    $response = wp_remote_get($api_url, array('timeout' => 30, 'sslverify' => false));

    if (is_wp_error($response)) {
        return "Error connecting to the API: " . esc_html($response->get_error_message());
    }

    $body = wp_remote_retrieve_body($response);
    if (empty($body)) {
        return "No response received from the API";
    }

    $tmpFile = tempnam(sys_get_temp_dir(), 'ipt_');
    file_put_contents($tmpFile, $body);

    try {
        $spreadsheet = \PhpOffice\PhpSpreadsheet\IOFactory::load($tmpFile);
        @unlink($tmpFile);

        $worksheet = $spreadsheet->getActiveSheet();
        $rows = $worksheet->toArray();

        if (empty($rows)) {
            return "Excel file is empty";
        }

        // First row = header
        $headers = array_map('trim', array_shift($rows));

        // Find key columns (Note: Farsi words are kept to match XLSX headers)
        $name_col = -1;
        $price_col = -1;
        $date_col = -1;
        foreach ($headers as $i => $h) {
            $hl = mb_strtolower($h);
            if (mb_strpos($hl, 'نام') !== false) $name_col = $i; // 'نام' = 'Name'
            if (mb_strpos($hl, 'قیمت') !== false) $price_col = $i; // 'قیمت' = 'Price'
            if (mb_strpos($hl, 'تاریخ') !== false) $date_col = $i; // 'تاریخ' = 'Date'
        }

        // Group by brand
        $grouped = array();
        foreach ($rows as $row) {
            if (count(array_filter($row)) === 0) continue;
            $name = ($name_col >= 0 && isset($row[$name_col])) ? $row[$name_col] : '';
            $factory = 'Others'; // Default group
            foreach ($ipt_brand_patterns as $brand => $keys) {
                foreach ($keys as $kw) {
                    if (mb_stripos($name, $kw) !== false) {
                        $factory = $brand;
                        break 2;
                    }
                }
            }
            $grouped[$factory][] = $row;
        }

        $out = "<div class='ipt-wrapper'>";
        foreach ($grouped as $factory => $items) {
            // Last price date = from the last row of the date column
            $last_date = '';
            if ($date_col >= 0) {
                $last_item = end($items);
                $last_date = isset($last_item[$date_col]) ? $last_item[$date_col] : '';
            }

            // Table title
            $out .= "<h3 class='ipt-factory-title' style='margin:18px 0 8px; font-size:18px; color:#2c3e50;'>";
            $out .= esc_html($factory);
            if ($last_date) {
                $out .= " <span style='font-size:14px;color:#777;'>(Last Price: " . esc_html($last_date) . ")</span>";
            }
            $out .= "</h3>";

            // Table
            $out .= "<div style='overflow-x:auto; margin-bottom:22px;'>";
            $out .= "<table class='ipt-table' style='width:100%; border-collapse: collapse; text-align:center;'>";
            $out .= "<thead style='background:#fafafa;'><tr>";
            foreach ($headers as $i => $h) {
                // The "Name" column is removed
                if ($i === $name_col) continue;
                // The "Date" column is removed
                if ($i === $date_col) continue;
                $out .= "<th style='padding:10px; border:1px solid #eee; font-weight:600;'>" . esc_html($h) . "</th>";
            }
            // Add "Fluctuation" column
            $out .= "<th style='padding:10px; border:1px solid #eee; font-weight:600;'>Fluctuation</th>";
            $out .= "</tr></thead><tbody>";

            $prev_price = null;
            foreach ($items as $row) {
                $out .= "<tr>";
                foreach ($row as $i => $cell) {
                    if ($i === $name_col || $i === $date_col) continue;
                    $out .= "<td style='padding:8px; border:1px solid #eee;'>" . esc_html($cell) . "</td>";
                }

                // Calculate fluctuation
                $percent = '-';
                if ($price_col >= 0 && isset($row[$price_col]) && is_numeric($row[$price_col]) && $prev_price !== null && $prev_price > 0) {
                    $percent = round((($row[$price_col] - $prev_price) / $prev_price) * 100, 2) . "%";
                }
                $out .= "<td style='padding:8px; border:1px solid #eee;'>" . esc_html($percent) . "</td>";

                if ($price_col >= 0 && isset($row[$price_col]) && is_numeric($row[$price_col])) {
                    $prev_price = $row[$price_col];
                }

                $out .= "</tr>";
            }
            $out .= "</tbody></table></div>";
        }
        $out .= "</div>";

        return $out;

    } catch (Exception $e) {
        @unlink($tmpFile);
        return "Error processing the file: " . esc_html($e->getMessage());
    }
}
add_shortcode('prices', 'ipt_prices_shortcode');

/**
 * Add basic CSS
 */
function ipt_enqueue_styles() {
    $css = "
    .ipt-table td{vertical-align:middle}
    .ipt-wrapper .ipt-factory-title{font-family:YekanBakh}
    .ipt-table th, .ipt-table td{font-family: YekanBakh; font-size:14px}
    ";
    wp_add_inline_style('wp-block-library', $css);
}
add_action('wp_enqueue_scripts', 'ipt_enqueue_styles');

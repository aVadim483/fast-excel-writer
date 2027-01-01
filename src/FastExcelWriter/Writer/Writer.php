<?php

namespace avadim\FastExcelWriter\Writer;

use avadim\FastExcelHelper\Helper;
use avadim\FastExcelWriter\Charts\Chart;
use avadim\FastExcelWriter\Excel;
use avadim\FastExcelWriter\Exceptions\Exception;
use avadim\FastExcelWriter\Exceptions\ExceptionFile;
use avadim\FastExcelWriter\RichText\RichText;
use avadim\FastExcelWriter\Sheet;

/**
 * Class Writer
 *
 * @package avadim\FastExcelWriter
 */
class Writer
{
    /** Number of significant digits Excel keeps in a numeric cell */
    protected const MAX_SIGNIFICANT_DIGITS = 15;

    /** Max number of characters of a cell value, a longer text makes the file unreadable for Excel */
    public const MAX_CELL_LENGTH = 32767;

    /** Error values of formula results */
    protected const ERROR_VALUES = [
        '#NULL!' => 1,
        '#DIV/0!' => 1,
        '#VALUE!' => 1,
        '#REF!' => 1,
        '#NAME?' => 1,
        '#NUM!' => 1,
        '#N/A' => 1,
        '#GETTING_DATA' => 1,
        '#SPILL!' => 1,
        '#CALC!' => 1,
        '#FIELD!' => 1,
        '#CONNECT!' => 1,
        '#BLOCKED!' => 1,
        '#UNKNOWN!' => 1,
        '#BUSY!' => 1,
    ];

    /** @var int|string|null */
    protected $bufferLimit = null;

    /** @var FileWriter[] */
    protected array $buffers = [];

    /** @var Excel Parent Excel object*/
    protected $excel;

    /** @var array */
    protected array $tempFiles = [];
    protected string $tempFilePrefix = '';

    /** @var string|null */
    protected ?string $tempDir = '';

    /** @var \ZipArchive */
    protected \ZipArchive $zip;

    protected ?int $compressionLevel = null;
    protected bool $autoDetectFormula = true;
    protected bool $autoConvertNumber = false;
    protected bool $sharedString = false;

    /** @var array|null Prepared date scoped to the current cell write. */
    protected ?array $preparedDateTime = null;

    /**
     * Paths of temp files still pending removal, keyed by path.
     * Used as a fallback cleanup on shutdown (e.g. after a fatal error).
     * Holds only strings, never $this, so instances stay garbage-collectable.
     *
     * @var array<string, bool>
     */
    protected static array $shutdownTempFiles = [];

    /** @var bool Whether the static shutdown cleanup has already been registered */
    protected static bool $shutdownRegistered = false;


    /**
     * Writer constructor
     *
     * @param array|null $options ;
     */
    public function __construct(?array $options = [])
    {
        if (!class_exists('\ZipArchive')) {
            throw new Exception('Error: ZipArchive class does not exist');
        }
        date_default_timezone_get() || date_default_timezone_set('UTC');//php.ini missing tz, avoid warning
        if (isset($options['excel'])) {
            $this->excel = $options['excel'];
        }
        if (!empty($options['temp_prefix'])) {
            $this->tempFilePrefix = $options['temp_prefix'];
        }
        else {
            $this->tempFilePrefix = uniqid('xlsx_writer_') . '_';
        }
        if (!empty($options['temp_dir'])) {
            $this->setTempDir($options['temp_dir']);
        }
        if (!empty($options['buffer_limit'])) {
            $this->setBufferLimit($options['buffer_limit']);
        }
        $level = $options['compression_level'] ?? null;
        if ($level !== null && (!is_int($level) || $level < 0 || $level > 9)) {
            throw new \InvalidArgumentException('Compression level must be between 0 and 9');
        }
        $this->compressionLevel = $level;
        $this->autoDetectFormula = (bool)($options['auto_detect_formula'] ?? true);
        $this->autoConvertNumber = !empty($options['auto_convert_number']);
        $this->sharedString = !empty($options['shared_string']);

        // Register a single, object-independent shutdown cleanup for orphaned temp files.
        // Note: we intentionally do NOT register [$this, 'removeFiles'] here, because that
        // keeps a global reference to the instance, preventing garbage collection and the
        // destructor from running until script shutdown (see issue #138). Normal cleanup is
        // done by __destruct(); the static handler below is only a fallback for temp files
        // left behind by a fatal error.
        self::registerShutdownCleanup();
    }

    /**
     * Writer destructor
     */
    public function __destruct()
    {
        $this->removeFiles();
    }

    /**
     * Register (once per process) a static shutdown handler that removes any temp files
     * that were not cleaned up by an instance destructor (e.g. after a fatal error).
     *
     * @return void
     */
    protected static function registerShutdownCleanup(): void
    {
        if (self::$shutdownRegistered) {
            return;
        }
        self::$shutdownRegistered = true;
        register_shutdown_function(static function () {
            foreach (self::$shutdownTempFiles as $tempFile => $flag) {
                if (is_file($tempFile)) {
                    @unlink($tempFile);
                }
            }
            self::$shutdownTempFiles = [];
        });
    }

    protected function _log($msg)
    {
        //echo $msg, "<br>\n";
    }

    /**
     * @param string $fileName
     *
     * @return FileWriter
     */
    public function makeFileWriter(string $fileName): FileWriter
    {
        if (isset($this->buffers[$fileName])) {
            $this->buffers[$fileName] = null;
        }
        $fileWriter = new FileWriter($fileName);
        if ($this->bufferLimit) {
            $fileWriter->setBufferLimit($this->bufferLimit);
        }
        $this->buffers[$fileName] = $fileWriter;

        return $this->buffers[$fileName];
    }

    /**
     * @param string $fileName
     *
     * @return ChartWriter
     */
    public function makeChartWriter(string $fileName): ChartWriter
    {
        if (isset($this->buffers[$fileName])) {
            $this->buffers[$fileName] = null;
        }
        $this->buffers[$fileName] = new ChartWriter($fileName);

        return $this->buffers[$fileName];
    }

    /**
     * @param Excel $excel
     */
    public function setExcel(Excel $excel)
    {
        $this->excel = $excel;
    }

    /**
     * @param string|null $tempDir
     */
    public function setTempDir(?string $tempDir = '')
    {
        if ($tempDir) {
            if (!is_dir($tempDir)) {
                $res = @mkdir($tempDir, 0755, true);
                if (!$res) {
                    throw new Exception('Cannot create directory "' . $tempDir . '"');
                }
            }
            $this->tempDir = realpath($tempDir);
            if ($tempFile = $this->makeTempFile('test')) {
                $this->removeTempFile($tempFile);
            }
        }
        else {
            $this->tempDir = '';
        }
    }

    /**
     * @param string|int $bufferLimit
     *
     * @return void
     */
    public function setBufferLimit($bufferLimit)
    {
        if (is_string($bufferLimit) && preg_match('/^\d+([KMG])$/', $bufferLimit, $matches)) {
            $bufferLimit = (int)$bufferLimit;
            if ($matches[1] === 'K') {
                $bufferLimit *= 1024;
            } elseif ($matches[1] === 'M') {
                $bufferLimit *= 1024 * 1024;
            } elseif ($matches[1] === 'G') {
                $bufferLimit *= 1024 * 1024 * 1024;
            }
        }
        else {
            $bufferLimit = (int)$bufferLimit;
        }
        if ($bufferLimit > 0) {
            $this->bufferLimit = $bufferLimit;
        }
    }

    /**
     * @param bool $option
     *
     * @return void
     */
    public function setSharedString(bool $option = true)
    {
        $this->sharedString = $option;
    }

    public function isFormulaDetectionEnabled(): bool
    {
        return $this->autoDetectFormula;
    }

    /** Use the same numeric coercion for display measurement and XML writing. */
    public function isNumericValue($value): bool
    {
        if (!is_string($value)) {
            return is_int($value) || is_float($value);
        }
        if (!$this->autoConvertNumber || $value === '') {
            return false;
        }
        $numeric = $value === '0' || ($value[0] !== '0' && preg_match('/^\d+$/', $value))
            || preg_match('/^-?(0|[1-9]\d*)(\.\d+)?$/', $value);
        return $numeric && strlen(ltrim(preg_replace('/[^0-9].*$/', '', ltrim($value, '+-')), '0')) <= self::MAX_SIGNIFICANT_DIGITS;
    }

    /**
     * @param string $name
     *
     * @return false|string
     */
    public function makeTempFileName(string $name)
    {
        if (!$this->tempDir) {
            $tempDir = sys_get_temp_dir();
            if (!is_writable($tempDir)) {
                $tempDir = getcwd();
            }
        }
        else {
            $tempDir = $this->tempDir;
        }
        $filename = $tempDir . '/' . $name . '.tmp';
        if (touch($filename, time(), time()) && is_writable($filename)) {
            return realpath($filename);
        }
        else {
            $error = 'Warning: tempdir ' . $tempDir . ' is not writeable';
            if (!$this->tempDir) {
                $error .= ', use ->setTempDir()';
            }
            throw new Exception($error);
        }
    }

    /**
     * @param string|null $key
     * @param string|null $zipName
     *
     * @return bool|string
     */
    public function makeTempFile(?string $key = null, ?string $zipName = null)
    {
        $filename = $this->makeTempFileName(uniqid($this->tempFilePrefix, true));
        if (!is_file($filename)) {
            throw new Exception('Cannot create temp file "' . $filename . '"');
        }

        if ($zipName) {
            $this->tempFiles['zip'][$zipName] = $filename;
            if (!$key) {
                $key = $zipName;
            }
        }
        if ($key) {
            $this->tempFiles['tmp'][$key] = $filename;
        }
        else {
            $this->tempFiles['tmp'][] = $filename;
        }

        // Track for the static shutdown fallback. Paths are unique (uniqid prefix),
        // so entries from different Writer instances never collide.
        self::$shutdownTempFiles[$filename] = true;

        return $filename;
    }

    /**
     * @param string $fileName
     *
     * @return void
     */
    protected function removeTempFile(string $fileName)
    {
        if (!empty($this->tempFiles['tmp'])) {
            foreach ($this->tempFiles['tmp'] as $key => $tempFile) {
                if ($tempFile === $fileName) {
                    if (is_file($tempFile)) {
                        @unlink($tempFile);
                    }
                    unset($this->tempFiles['tmp'][$key], self::$shutdownTempFiles[$tempFile]);
                    break;
                }
            }
        }
    }

    /**
     * @return void
     */
    public function removeFiles()
    {
        foreach ($this->buffers as $name => $buffer) {
            if ($buffer) {
                $buffer->close();
                $this->buffers[$name] = null;
            }
        }

        if (!empty($this->tempFiles['tmp'])) {
            foreach ($this->tempFiles['tmp'] as $tempFile) {
                if (is_file($tempFile)) {
                    @unlink($tempFile);
                }
                unset(self::$shutdownTempFiles[$tempFile]);
            }
            $this->tempFiles['tmp'] = [];
        }
        if (!empty($this->zip) && is_file($this->zip->filename)) {
            @unlink($this->zip->filename);
        }
    }

    /**
     * @param string $localName
     * @param string $contents
     *
     * @return false|string
     */
    public function writeToTemp(string $localName, string $contents)
    {
        $tmpFile = $this->makeTempFile(null, $localName);
        if ($tmpFile && file_put_contents($tmpFile, $contents) !== false) {
            return $tmpFile;
        }

        return false;
    }

    /**
     * @param string $fileName
     * @param bool|null $overWrite
     * @param array|null $metadata
     *
     * @return bool
     */
    public function saveToFile(string $fileName, ?bool $overWrite = true, ?array $metadata = []): bool
    {
        $relationShips = [
            'default' => [
                'rels' => ['content_type' => 'application/vnd.openxmlformats-package.relationships+xml'],
                'xml' => ['content_type' => 'application/xml'],
            ],
            'override' => [
                'docProps/core.xml' => [
                    'content_type' => 'application/vnd.openxmlformats-package.core-properties+xml',
                    'rel' => 'root',
                    'schema' => 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties',
                ],
                'docProps/app.xml' => [
                    'content_type' => 'application/vnd.openxmlformats-officedocument.extended-properties+xml',
                    'rel' => 'root',
                    'schema' => 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties',
                ],
                'xl/workbook.xml' => [
                    'content_type' => 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
                    'rel' => 'root',
                    'schema' => 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument',
                ],
            ],
            'rel_id' => ['workbook' => 0],
        ];

        $sheets = $this->excel->getSheets();
        if (empty($sheets)) {
            ExceptionFile::throwNew('No worksheets defined');
        }
        if (!is_dir(dirname($fileName))) {
            ExceptionFile::throwNew('Directory "%s" for output file is not exist', dirname($fileName));
        }
        if (file_exists($fileName)) {
            if (!$overWrite) {
                ExceptionFile::throwNew('File "%s" already exists', $fileName);
            }
            if ($overWrite && is_writable($fileName)) {
                @unlink($fileName); //if the zip already exists, remove it
            }
            else {
                ExceptionFile::throwNew('File "%s" is not writeable', $fileName);
            }
        }

        $this->zip = new \ZipArchive();
        $result = $this->zip->open($fileName, \ZIPARCHIVE::CREATE);
        if ($result !== TRUE) {
            ExceptionFile::throwNew('Unable to create zip "%s". Error code "%s"', $fileName, $result);
        }

        try {
        // add sheets
        //$this->zip->addEmptyDir('xl/worksheets/');

        // xl/worksheets/sheet{%n}.xml -- workbook
        // xl/comments{%n}.xml
        // xl/drawings/vmlDrawing{%n}.vml
        // xl/drawings/drawing{%n}.xml
        // xl/charts/chart{%n}.xml
        // xl/drawings/_rels/drawing{%n}.xml.rels
        $this->_writeSheetsFiles($sheets, $relationShips);

        //$this->zip->addFile($this->_writeStylesXML(), 'xl/styles.xml');
        $this->_writeStylesXML();
        $relationShips['override']['xl/styles.xml'] = [
            'content_type' => 'application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml',
            'rel' => 'workbook',
            'schema' => 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles',
            'r_id' => 'rId' . (++$relationShips['rel_id']['workbook']),
        ];

        // 'xl/media/image{%n}.jpg'
        $this->_writeMediaFiles($relationShips);

        // 'xl/sharedStrings.xml' -- workbook
        $this->_writeSharedStrings($relationShips);

        // 'xl/theme/theme{%n}.xml' -- workbook
        $this->_writeThemesFiles($relationShips);

        foreach ($this->buffers as $name => $buffer) {
            if ($buffer) {
                $buffer->close();
                $this->buffers[$name] = null;
            }
        }

        $this->writeToTemp('xl/workbook.xml', $this->_buildWorkbookXML($this->excel));
        $this->writeToTemp('xl/_rels/workbook.xml.rels', $this->_buildWorkbookRelsXML($relationShips));
        $this->writeToTemp('docProps/app.xml', $this->_buildAppXML($metadata));
        $this->writeToTemp('docProps/core.xml', $this->_buildCoreXML($metadata));
        $this->writeToTemp('_rels/.rels', $this->_buildRelationshipsXML($relationShips));
        $this->writeToTemp('[Content_Types].xml', $this->_buildContentTypesXML($relationShips));
/* for debug
------------
        $samplesFile = __DIR__ . '/../samples.php';
        if (is_file($samplesFile)) {
            $samples = include($samplesFile);
        }
        else {
            $samples = [];
        }
*/
        $samples = [];

        $this->writeEntryToZip('[Content_Types].xml', $samples);
        $this->writeEntriesToZip('_rels/', $samples);
        $this->writeEntriesToZip('xl/workbook.xml', $samples);
        $this->writeEntriesToZip('xl/_rels/', $samples);
        $this->writeEntriesToZip('xl/worksheets/sheet', $samples);
        $this->writeEntriesToZip('xl/worksheets/_rels/', $samples);
        $this->writeEntriesToZip('xl/', $samples);
        $this->writeEntriesToZip('', $samples);
        if ($this->compressionLevel !== null) {
            $method = $this->compressionLevel === 0 ? \ZipArchive::CM_STORE : \ZipArchive::CM_DEFLATE;
            for ($i = 0; $i < $this->zip->numFiles; ++$i) {
                if (!$this->zip->setCompressionIndex($i, $method, $this->compressionLevel)) {
                    ExceptionFile::throwNew('Unable to set ZIP compression for entry %d', $i);
                }
            }
        }
            $completed = true;
        }
        finally {
            // always release the zip handle, even if writing an entry threw,
            // so the output file is not left locked (Windows) with a dangling resource.
            // Entries are written to the archive on close(), that is where a full disk or
            // a zip64 limit shows up - a silent false here would leave a truncated file
            $closed = $this->zip->close();
            if (!empty($completed) && !$closed) {
                ExceptionFile::throwNew('Unable to write zip "%s"', $fileName);
            }
        }

        return true;
    }

    /**
     * @param string $inputFile
     * @param string $outputFile
     * @param array $relationShips
     *
     * @return bool
     */
    public function _replaceSheets(string $inputFile, string $outputFile, array $relationShips): bool
    {
        if (!copy($inputFile, $outputFile)) {
            ExceptionFile::throwNew('Cannot to write file "%s"', $outputFile);
        }

        $this->zip = new \ZipArchive();
        $result = $this->zip->open($outputFile, \ZIPARCHIVE::CREATE);
        if ($result !== TRUE) {
            ExceptionFile::throwNew('Unable to open zip "%s". Error code "%s"', $outputFile, $result);
        }
        $entryList = [];
        for ($i = 0; $i < $this->zip->numFiles; $i++) {
            $entryList[$i] = $this->zip->getNameIndex($i);
        }
        $sheets = $this->excel->getSheets();
        $relationShips = [];
        $this->_writeSheetsFiles($sheets, $relationShips);
        foreach ($entryList as $index => $name) {
            if (strpos($name, 'xl/worksheets/sheet') === 0 && !empty($this->tempFiles['zip'][$name])) {
                if (version_compare(PHP_VERSION, '8.3.0') >= 0) {
                    $this->zip->replaceFile($this->tempFiles['zip'][$name], $index);
                }
                else {
                    $this->zip->addFile($this->tempFiles['zip'][$name], $name);
                }
            }
        }

        $this->zip->close();

        return true;
    }

    /**
     * @param string $outputFile
     *
     * @return bool
     */
    public function _replaceStyles(string $outputFile): bool
    {
        $this->zip = new \ZipArchive();
        $result = $this->zip->open($outputFile, \ZIPARCHIVE::CREATE);
        if ($result !== TRUE) {
            ExceptionFile::throwNew('Unable to open zip "%s". Error code "%s"', $outputFile, $result);
        }
        $stylesFile = $this->_writeStylesXML();
        if ($stylesFile) {
            $this->zip->addFile($stylesFile, 'xl/styles.xml');

            $this->zip->close();

            return true;
        }

        return false;
    }

    /**
     * @param string $entry
     * @param array|null $samples
     *
     * @return void
     */
    protected function writeEntryToZip(string $entry, ?array $samples = [])
    {
        if (!isset($this->tempFiles['zip'][$entry])) {
            ExceptionFile::throwNew('Entry "%s" is not defined', $entry);
        }
        $file = !empty($samples[$entry]) ? $samples[$entry] : $this->tempFiles['zip'][$entry];
        if (!$this->zip->addFile($file, $entry)) {
            ExceptionFile::throwNew('Could not write entry "%s" to zip', $entry);
        }
        else {
            $this->_log($entry . ' => ' . $file);
        }
        unset($this->tempFiles['zip'][$entry]);
    }

    /**
     * @param string|null $mask
     * @param array|null $samples
     *
     * @return void
     */
    protected function writeEntriesToZip(?string $mask, ?array $samples = [])
    {
        if ($mask) {
            $list = [];
            foreach ($this->tempFiles['zip'] as $entry => $file) {
                if (strpos($entry, $mask) === 0) {
                    $list[$entry] = $file;
                    unset($this->tempFiles['zip'][$entry]);
                }
            }
        }
        else {
            $list = $this->tempFiles['zip'];
        }
        ksort($list);
        foreach ($list as $entry => $file) {
            $file = !empty($samples[$entry]) ? $samples[$entry] : $file;
            if (!$this->zip->addFile($file, $entry)) {
                $error = $this->zip->getStatusString();
                ExceptionFile::throwNew('Could not write entry "%s" to zip (error: %s)', $entry, $error);
            }
            else {
                $this->_log($entry . ' => ' . $file);
            }
        }
    }

    /**
     * @param Sheet[] $sheets
     * @param array $relationShips
     *
     * @return true
     */
    protected function _writeSheetsFiles(array $sheets, array &$relationShips = []): bool
    {
        $chartIdx = 0;
        foreach ($sheets as $sheet) {
            if (!$sheet->open) {
                // open and write areas
                $this->writeSheetDataBegin($sheet);
            }
            $this->writeSheetDataEnd($sheet);//making sure all footers have been written
            if (!isset($relationShips['rel_id']['workbook'])) {
                $relationShips['rel_id']['workbook'] = 0;
            }
            $sheet->relId = 'rId' . (++$relationShips['rel_id']['workbook']);
            $relationShips['override']['xl/worksheets/' . $sheet->xmlName] = [
                'content_type' => 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml',
                'rel' => 'workbook',
                'schema' => 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet',
                'r_id' => $sheet->relId,
            ];

            $xmlContent = $sheet->getXmlRels();
            if ($xmlContent) {
                $entry = 'xl/worksheets/_rels/' . $sheet->xmlName . '.rels';
                $this->writeToTemp($entry, $xmlContent);
            }

            $chartList = $sheet->getCharts();
            if ($chartList) {
                // 'xl/charts/chart{%n}.xml'
                foreach ($chartList as $chart) {
                    $chart->fileName = 'chart' . (++$chartIdx) . '.xml';
                    $entry = 'xl/charts/' . $chart->fileName;
                    $this->_writeChartFile($entry, $chart, $relationShips);
                    if (empty($relationShips['override'][$entry])) {
                        $relationShips['override'][$entry] = [
                            'content_type' => 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml',
                        ];
                    }
                }
            }

            $commentList = $sheet->getNotes();
            if ($commentList) {
                // 'xl/comments{%n}.xml'
                $entry = 'xl/comments' . $sheet->index . '.xml';
                $this->_writeCommentsFile($entry, $commentList, $relationShips);

                // 'xl/drawings/vmlDrawing{%n}.vml'
                $entry = 'xl/drawings/vmlDrawing' . $sheet->index . '.vml';
                $this->_writeCommentOldStyleShape($entry, $commentList, $relationShips);
                if (empty($relationShips['default']['vml'])) {
                    $relationShips['default']['vml'] = [
                        'content_type' => 'application/vnd.openxmlformats-officedocument.vmlDrawing',
                    ];
                }
            }

            $imageList = $sheet->getImages();
            if ($imageList || $chartList) {
                // 'xl/drawings/drawing{%n}.xml'
                // 'xl/drawings/_rels/drawing{%n}.xml.rels'
                $entry = 'xl/drawings/drawing' . $sheet->index . '.xml';
                $this->_writeDrawingFile($entry, $imageList, $chartList, $relationShips);
                if (empty($relationShips['override'][$entry])) {
                    $relationShips['override'][$entry] = [
                        'content_type' => 'application/vnd.openxmlformats-officedocument.drawing+xml',
                    ];
                }
            }
        }

        return true;
    }

    /**
     * @param array $relationShips
     */
    protected function _writeThemesFiles(array &$relationShips)
    {
        $themes = $this->excel->getThemes();
        if ($themes) {
            foreach ($themes as $num => $theme) {
                $entry = 'xl/theme/theme' . $num . '.xml';
                if ($this->writeToTemp($entry, $this->_buildThemeXML())) {
                    $relationShips['override'][$entry] = [
                        'content_type' => 'application/vnd.openxmlformats-officedocument.theme+xml',
                        'rel' => 'workbook',
                        'schema' => 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme',
                        'r_id' => 'rId' . (++$relationShips['rel_id']['workbook']),
                    ];
                }
            }
        }
    }

    /**
     * @param array $relationShips
     *
     * @return string|null
     */
    protected function _writeSharedStrings(array &$relationShips): ?string
    {
        $sharedStrings = $this->excel->getSharedStrings();
        if (!$sharedStrings) {
            return null;
        }

        $uniqueCount = count($sharedStrings);
        // total number of references == number of addSharedString() calls == sum of per-string counts
        $count = $this->excel->getSharedStringsRefCount();

        $entry = 'xl/sharedStrings.xml';
        $tmpFile = $this->makeTempFile(null, $entry);
        // stream the <si> entries straight to the temp file (buffered) instead of building the
        // whole XML in memory, so peak memory at save() stays ~1x of the (already in-memory) table
        $fileWriter = $this->makeFileWriter($tmpFile);
        $fileWriter->write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            . '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="' . $count . '" uniqueCount="' . $uniqueCount . '">');
        foreach ($sharedStrings as $string => $info) {
            if (empty($info['rich_text'])) {
                $fileWriter->write('<si><t xml:space="preserve">' . $string . '</t></si>');
            }
            else {
                $fileWriter->write('<si>' . $info['rich_text'] . '</si>');
            }
        }
        $fileWriter->write('</sst>');
        $fileWriter->close();

        $relationShips['override'][$entry] = [
            'content_type' => 'application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml',
            'rel' => 'workbook',
            'schema' => 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings',
            'r_id' => 'rId' . (++$relationShips['rel_id']['workbook']),
        ];

        return $tmpFile;
    }

    /**
     * @param array $relationShips
     */
    protected function _writeMediaFiles(array &$relationShips)
    {
        $imageList = $this->excel->getImageFiles();
        if ($imageList) {
            foreach ($imageList as $image) {
                if (empty($relationShips['default'][$image['name']])) {
                    $relationShips['default'][$image['extension']] = [
                        'content_type' => $image['mime_type'],
                    ];
                }
            }
        }
    }

    /**
     * @param string $entry
     * @param array $commentList
     * @param array $relationShips
     *
     * @return string|null
     */
    protected function _writeCommentsFile(string $entry, array $commentList, array &$relationShips): ?string
    {
        $result = null;
        if ($commentList) {
            $nameSpaces = [
                'xmlns' => 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
                'xmlns:mc' => 'http://schemas.openxmlformats.org/markup-compatibility/2006',
                'mc:Ignorable' => 'xr',
                'xmlns:xr' => 'http://schemas.microsoft.com/office/spreadsheetml/2014/revision',
            ];
            $xmlString = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
            $xmlString .= '<comments' . self::tagAttributes($nameSpaces) . '>';
            $xmlString .= '<authors><author/></authors>';
            $xmlString .= '<commentList>';
            foreach ($commentList as $comment) {
                $xmlString .= '<comment ref="' . $comment['cell'] . '" authorId="0"  shapeId="0" xr:uid="{' . Excel::generateUuid() . '}">';
                $xmlString .= '<text>' . $comment['text'] . '</text>';
                $xmlString .= '</comment>';
            }
            $xmlString .= '</commentList>';
            $xmlString .= '</comments>';

            if ($result = $this->writeToTemp($entry, $xmlString)) {
                $relationShips['override'][$entry] = [
                    'content_type' => 'application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml',
                ];
            }
        }
        return $result ?: null;
    }

    /**
     * @param string $entry
     * @param array $commentList
     * @param array $relationShips
     *
     * @return string|null
     */
    protected function _writeCommentOldStyleShape(string $entry, array $commentList, array &$relationShips): ?string
    {
        $drawingCnt = 0;
        if ($commentList) {
            $nameSpaces = [
                'xmlns:v' => 'urn:schemas-microsoft-com:vml',
                'xmlns:o' => 'urn:schemas-microsoft-com:office:office',
                'xmlns:x' => 'urn:schemas-microsoft-com:office:excel',
            ];
            $xmlDrawing = '<xml' . self::tagAttributes($nameSpaces) . '>';
            $xmlDrawing .= '<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout>';
            $xmlDrawing .= '<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe">';
            $xmlDrawing .= '<v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/>';
            $xmlDrawing .= '</v:shapetype>';
            foreach ($commentList as $comment) {
                $id = 1024 + (++$drawingCnt);
                $style = 'position:absolute;margin-left:' . $comment['style']['margin_left'] . ';margin-top:'  . $comment['style']['margin_top'] . ';'
                    . 'width:'  . $comment['style']['width'] . ';height:'  . $comment['style']['height'] . ';z-index:1;';
                if (empty($comment['style']['show'])) {
                    $style .= 'visibility:hidden';
                }
                $noFill = $comment['style']['fill_color'] === 'none';
                $xmlDrawing .= '<v:shape id="_x0000_s' . $id . '" type="#_x0000_t202" style="' . $style . '"'
                    . ($noFill ? ' filled="f"' : ' fillcolor="' . $comment['style']['fill_color'] . '"') . ' o:insetmode="auto">';
                $xmlDrawing .= ($noFill ? '<v:fill on="f"/>' : '<v:fill color2="' . $comment['style']['fill_color'] . '"/>')
                    . '<v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/>';
                $xmlDrawing .= '<v:textbox style="mso-direction-alt:auto">';
                $xmlDrawing .= '<div style="text-align:' . ($this->excel->isRightToLeft() ? 'right' : 'left') . '"/>';
                $xmlDrawing .= '</v:textbox>';
                $xmlDrawing .= '<x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/>';
                $xmlDrawing .= '<x:AutoFill>False</x:AutoFill>';
                $xmlDrawing .= '<x:Row>' . $comment['row_index'] . '</x:Row><x:Column>' . $comment['col_index'] . '</x:Column>';
                $xmlDrawing .= '</x:ClientData></v:shape>';
            }
            $xmlDrawing .= '</xml>';

            return $this->writeToTemp($entry, $xmlDrawing) ?: null;
        }
        return null;
    }

    protected function _writeChartFile(string $entry, Chart $chart, array &$relationShips)
    {
        $chartWriter = $this->makeChartWriter($this->makeTempFile(null, $entry));
        $chartWriter->writeChartXml($chart);
        $chartWriter->close();
    }

    /**
     * @param string $entry
     * @param array $imageList
     * @param array $chartList
     * @param array $relationShips
     */
    protected function _writeDrawingFile(string $entry, array $imageList, array $chartList, array &$relationShips)
    {
        $fileWriter = $this->makeFileWriter($this->makeTempFile(null, $entry));

        $relations = [];
        $fileWriter->write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>');
        
        $nameSpaces = [
            'xmlns:xdr' => 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing',
            'xmlns:a' => 'http://schemas.openxmlformats.org/drawingml/2006/main',
        ];
        $fileWriter->startElement('<xdr:wsDr' . self::tagAttributes($nameSpaces) . '>');

        $objectId = 0;
        foreach ($imageList as $image) {
            $objectId = $image['id'];
            $rId = $image['r_id'];
            $baseName = $image['original'];
            $x = Excel::pixelsToEMU($image['x']);
            $y = Excel::pixelsToEMU($image['y']);
            $width = Excel::pixelsToEMU($image['width']);
            $height = Excel::pixelsToEMU($image['height']);

            $fileWriter->startElement('xdr:oneCellAnchor');

            $fileWriter->startElement('xdr:from');
            $fileWriter->writeElement("<xdr:col>{$image['col_index']}</xdr:col>");
            $fileWriter->writeElement("<xdr:colOff>{$x}</xdr:colOff>");
            $fileWriter->writeElement("<xdr:row>{$image['row_index']}</xdr:row>");
            $fileWriter->writeElement("<xdr:rowOff>{$y}</xdr:rowOff>");
            $fileWriter->endElement();

            $fileWriter->writeElement("<xdr:ext cx=\"{$width}\" cy=\"{$height}\"/>");
            $fileWriter->startElement('xdr:pic');

            $fileWriter->startElement('xdr:nvPicPr');
            if (!empty($image['hyperlink'])) {
                $fileWriter->startElement('xdr:cNvPr', ['id' => $objectId, 'name' => self::xmlSpecialChars($baseName)]);
                $fileWriter->writeElement("<a:hlinkClick xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:id=\"" . $image['hyperlink']['r_id'] . "\"/>");
                $fileWriter->endElement();
                $relations[] = [
                    'r_id' => $image['hyperlink']['r_id'],
                    'target' => $image['hyperlink']['link'],
                    'schema' => 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink',
                    'target_mode' => 'External',
                ];
            }
            else {
                $fileWriter->writeElement("<xdr:cNvPr id=\"{$objectId}\" name=\"" . self::xmlSpecialChars($baseName) . "\"/>");
            }
            $fileWriter->startElement('xdr:cNvPicPr');
            $fileWriter->writeElement("<a:picLocks noChangeAspect=\"1\"/>");
            $fileWriter->endElement();
            $fileWriter->endElement();

            $fileWriter->startElement('xdr:blipFill');
            $fileWriter->writeElement("<a:blip xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:embed=\"{$rId}\"/>");
            $fileWriter->writeElement("<a:stretch><a:fillRect/></a:stretch>");
            $fileWriter->endElement();

            $fileWriter->startElement('xdr:spPr');
            $fileWriter->writeElement("<a:xfrm rot=\"0\"/><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>");
            /* !!
            $fileWriter->startElement('a:xfrm');
            $fileWriter->writeElement("<a:off x=\"{$x}\" y=\"{$y}\"/>");
            $fileWriter->writeElement("<a:ext cx=\"{$width}\" cy=\"{$height}\"/>");
            $fileWriter->endElement(); // </a:xfrm>
            $fileWriter->writeElement("<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>");
            */
            $fileWriter->endElement(); // </xdr:spPr>

            $fileWriter->endElement();

            $fileWriter->writeElement('<xdr:clientData/>');

            $fileWriter->endElement();

            $relations[] = [
                'r_id' => $rId,
                'target' => '../media/' . $image['name'],
                'schema' => 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
            ];
        }

        $objectId++;
        foreach ($chartList as $chartIdx => $chart) {
            $relId = ($objectId + $chartIdx) * 1025;
            $tl = $chart->getTopLeftPosition();
            $tl['colRow'] = Excel::rangeDimension($tl['cell']);

            $br = $chart->getBottomRightPosition();
            $br['colRow'] = Excel::rangeDimension($br['cell']);

            $fileWriter->startElement('xdr:twoCellAnchor');

            $fileWriter->startElement('xdr:from');
            $fileWriter->writeElement('xdr:col', $tl['colRow']['colIndex']);
            $fileWriter->writeElement('xdr:colOff', Excel::pixelsToEMU($tl['xOffset']));
            $fileWriter->writeElement('xdr:row', $tl['colRow']['rowIndex']);
            $fileWriter->writeElement('xdr:rowOff', Excel::pixelsToEMU($tl['yOffset']));
            $fileWriter->endElement();
            $fileWriter->startElement('xdr:to');
            $fileWriter->writeElement('xdr:col', $br['colRow']['colIndex']);
            $fileWriter->writeElement('xdr:colOff', Excel::pixelsToEMU($br['xOffset']));
            $fileWriter->writeElement('xdr:row', $br['colRow']['rowIndex']);
            $fileWriter->writeElement('xdr:rowOff', Excel::pixelsToEMU($br['yOffset']));
            $fileWriter->endElement();

            $fileWriter->startElement('xdr:graphicFrame');
            $fileWriter->writeAttribute('macro', '');
            $fileWriter->startElement('xdr:nvGraphicFramePr');
            $fileWriter->startElement('xdr:cNvPr');
            $fileWriter->writeAttribute('name', self::xmlSpecialChars($chart->getName()));
            $fileWriter->writeAttribute('id', $relId);
            $fileWriter->endElement();
            $fileWriter->startElement('xdr:cNvGraphicFramePr');
            $fileWriter->startElement('a:graphicFrameLocks');
            $fileWriter->endElement();
            $fileWriter->endElement();
            $fileWriter->endElement();

            $fileWriter->startElement('xdr:xfrm');
            $fileWriter->startElement('a:off');
            $fileWriter->writeAttribute('x', '0');
            $fileWriter->writeAttribute('y', '0');
            $fileWriter->endElement();
            $fileWriter->startElement('a:ext');
            $fileWriter->writeAttribute('cx', '0');
            $fileWriter->writeAttribute('cy', '0');
            $fileWriter->endElement();
            $fileWriter->endElement();

            $fileWriter->startElement('a:graphic');
            $fileWriter->startElement('a:graphicData');
            $fileWriter->writeAttribute('uri', 'http://schemas.openxmlformats.org/drawingml/2006/chart');
            $fileWriter->startElement('c:chart');
            $fileWriter->writeAttribute('xmlns:c', 'http://schemas.openxmlformats.org/drawingml/2006/chart');
            $fileWriter->writeAttribute('xmlns:r', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships');
            //$fileWriter->writeAttribute('r:id', 'rId' . ($chartIdx + 1));
            $fileWriter->writeAttribute('r:id', $chart->rId);
            $fileWriter->endElement();
            $fileWriter->endElement();
            $fileWriter->endElement();
            $fileWriter->endElement();

            $fileWriter->startElement('xdr:clientData');
            $fileWriter->endElement();

            $fileWriter->endElement();

            $relations[] = [
                //'r_id' => 'rId' . ($chartIdx + 1),
                'r_id' => $chart->rId,
                'target' => '../charts/' . $chart->fileName,
                'schema' => 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart',
            ];
        }

        $fileWriter->endElement(); // '</xdr:wsDr>'
        $fileWriter->close();
        if ($relations) {
            $xmlRelations = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
            $xmlRelations .= '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">';
            foreach ($relations as $relData) {
                $xmlRelations .= '<Relationship Id="' . $relData['r_id'] . '" Type="' . $relData['schema'] . '" Target="' . self::xmlSpecialChars($relData['target']) . '"';
                if (!empty($relData['target_mode'])) {
                    $xmlRelations .= ' TargetMode="' . $relData['target_mode'] . '"';
                }
                $xmlRelations .= '/>';
            }
            $xmlRelations .= '</Relationships>';
            $entryRel = str_replace('xl/drawings/drawing', 'xl/drawings/_rels/drawing', $entry) . '.rels'; //xl/drawings/_rels/drawing' . $sheet->index . '.xml.rels';
            $this->writeToTemp($entryRel, $xmlRelations);
        }
    }

    /**
     * @param Sheet $sheet
     *
     * @return FileWriter
     */
    protected function _writeSheetHead(Sheet $sheet): FileWriter
    {
        $fileWriter = $this->makeFileWriter($this->makeTempFile($sheet->index . ':sheetHead'));
        $fileWriter->write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' . "\n");
        $nameSpaces = [
            'xmlns' => 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
            'xmlns:r' => 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
            'xmlns:xdr' => 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing',
            'xmlns:mc' => 'http://schemas.openxmlformats.org/markup-compatibility/2006',
            //'mc:Ignorable' => 'x14ac xr xr2 xr3',
            //'xmlns:x14ac' => 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac',
            'xmlns:xr' => 'http://schemas.microsoft.com/office/spreadsheetml/2014/revision',
            'mc:Ignorable' => 'xr',
            //'xmlns:xr2' => 'http://schemas.microsoft.com/office/spreadsheetml/2015/revision2',
            //'xmlns:xr3' => 'http://schemas.microsoft.com/office/spreadsheetml/2016/revision3',
            'xr:uid' => '{' . Excel::generateUuid() . '}',
        ];
        $fileWriter->write('<worksheet' . self::tagAttributes($nameSpaces) . '>');

        $sheetPr = $sheet->getSheetProperties();
        if ($sheetPr) {
            $fileWriter->write('<sheetPr>');
            foreach ($sheetPr as $item) {
                $fileWriter->write('<' . $item['_tag'] . self::tagAttributes($item['_attr']) . '/>');
            }
            //$fileWriter->write('<pageSetUpPr fitToPage="1"/>');
            $fileWriter->write('</sheetPr>');
        }

        $minCell = $sheet->minCell();
        $maxCell = $sheet->maxCell();
        if ($minCell === $maxCell) {
            $fileWriter->write('<dimension ref="' . $minCell . '"/>');
        }
        else {
            $fileWriter->write('<dimension ref="' . $minCell . ':' . $maxCell . '"/>');
        }

        $fileWriter->write('<sheetViews>');

        $sheetViews = $sheet->getSheetViews();
        $fileWriter->write('<sheetView' . self::tagAttributes($sheetViews[0]['_attr']) . '>');
        if (!empty($sheetViews[0]['_items'])) {
            foreach ($sheetViews[0]['_items'] as $item) {
                $fileWriter->write('<' . $item['_tag'] . self::tagAttributes($item['_attr']) . '/>');
            }
        }
        $fileWriter->write('</sheetView>');

        $fileWriter->write('</sheetViews>');

        $sheetFormatPr = $sheet->getSheetFormatPr();
        if ($sheetFormatPr) {
            $fileWriter->write('<sheetFormatPr ' . self::tagAttributes($sheetFormatPr) . '/>');
        }

        $cols = $sheet->getColAttributes();
        if ($cols) {
            $fileWriter->write('<cols>');
            foreach ($cols as $colSettings) {
                $fileWriter->write('<col' . self::tagAttributes($colSettings) . '/>');
            }
            $fileWriter->write('</cols>');
        }

        return $fileWriter;
    }

    /**
     * @param Sheet $sheet
     */
    public function writeSheetDataBegin(Sheet $sheet)
    {
        //if already initialized
        if ($sheet->open) {
            return;
        }

        $sheet->writeDataBegin($this);
    }

    /**
     * @param array $attributes
     *
     * @return string
     */
    public static function tagAttributes(array $attributes): string
    {
        $result = '';
        foreach ($attributes as $key => $val) {
            if ($val === true) {
                $val = 'true';
            }
            elseif ($val === false) {
                $val = 'false';
            }
            $result .= ' ' . $key . '="' . $val . '"';
        }

        return $result;
    }

    /**
     * @param $value
     *
     * @return string
     */
    public static function floatStr($value): string
    {
        return str_replace(',', '.', sprintf('%.15G', (float)$value));
    }

    /**
     * @param string $tagName
     * @param array $tagOptions
     *
     * @return string
     */
    protected function _makeTag(string $tagName, array $tagOptions): string
    {
        if (isset($tagOptions['__kids'])) {
            $kids = $tagOptions['__kids'];
            unset($tagOptions['__kids']);
        }
        if ($tagOptions) {
            $result = '<' . $tagName . self::tagAttributes($tagOptions);
        }
        else {
            $result = '<' . $tagName;
        }
        if (empty($kids)) {
            $result .= '/>';
        }
        else {
            $result .= '>';
            foreach ($kids as $tag) {
                $result .= $this->_makeTag($tag['__name'], $tag['__attr']);
            }
            $result .= '</' . $tagName . '>';
        }

        return $result;
    }

    /**
     * @param Sheet $sheet
     */
    public function writeSheetDataEnd(Sheet $sheet)
    {
        if ($sheet->close) {
            return;
        }

        $sheet->writeDataEnd();

        // <sheetProtection>
        if (($options = $sheet->getProtection()) && !empty($options['sheet'])) {
            $sheet->fileWriter->write('<sheetProtection' . self::tagAttributes($options) . '/>');
        }

        // <autoFilter>
        if ($sheet->autoFilter) {
            if (strpos($sheet->autoFilter, ':')) {
                $sheet->fileWriter->write('<autoFilter ref="' . $sheet->autoFilter . '"/>');
            }
            else {
                $minCell = $sheet->autoFilter;
                $maxCell = Excel::cellAddress($sheet->rowCountWritten, $sheet->colCountWritten);
                $sheet->fileWriter->write('<autoFilter ref="' . $minCell . ':' . $maxCell . '"/>');
            }
        }

        // <mergeCells>
        $mergedCells = $sheet->getMergedCells();
        if ($mergedCells) {
            $sheet->fileWriter->write('<mergeCells>');
            foreach ($mergedCells as $range) {
                $sheet->fileWriter->write('<mergeCell ref="' . $range . '"/>');
            }
            $sheet->fileWriter->write('</mergeCells>');
        }

        // <conditionalFormatting>
        $extConditional = [];
        if ($conditional = $sheet->getConditionalFormatting()) {
            $formulaConverter = [$this->excel->formulaConverter , 'normalize'];
            foreach ($conditional as $idx => $cond) {
                // a rule referring to another sheet is written to the x14 extension list only
                if ($cond->isExternal($formulaConverter)) {
                    $extConditional[$idx + 1] = $cond;
                }
                else {
                    $sheet->fileWriter->write($cond->toXml($idx + 1, $formulaConverter));
                }
            }
        }

        // <dataValidations>
        $extValidations = [];
        if ($validations = $sheet->getDataValidations()) {
            $formulaConverter = [$this->excel->formulaConverter , 'normalize'];
            $plainValidations = [];
            foreach ($validations as $validation) {
                // a rule referring to another sheet is written to the x14 extension list only,
                // the plain <dataValidation> element does not support it
                if ($validation->isExternal($formulaConverter)) {
                    $extValidations[] = $validation;
                }
                else {
                    $plainValidations[] = $validation;
                }
            }
            if ($plainValidations) {
                $sheet->fileWriter->write('<dataValidations count="' . count($plainValidations) . '">');
                foreach ($plainValidations as $validation) {
                    $sheet->fileWriter->write($validation->toXml($formulaConverter));
                }
                $sheet->fileWriter->write('</dataValidations>');
            }
        }

        // <hyperlinks>
        $links = $sheet->getHyperlinks();
        if ($links) {
            $sheet->fileWriter->write('<hyperlinks>');
            foreach ($links as $data) {
                if ($data['external']) {
                    $tag = '<hyperlink ref="' . $data['ref'] . '" r:id="rId' . $data['id'] . '" ';
                    if (!empty($data['location'])) {
                        $tag .= 'location="' . self::xmlSpecialChars($data['location']) . '"';
                    }
                    $tag .= '/>';
                }
                else {
                    $tag = '<hyperlink ref="' . $data['ref'] . '" location="' . self::xmlSpecialChars($data['location']) . '" />';
                }
                $sheet->fileWriter->write($tag);
            }
            $sheet->fileWriter->write('</hyperlinks>');
        }

        foreach ($sheet->getPageOptions() as $nodeName => $nodeOptions) {
            $sheet->fileWriter->write($this->_makeTag($nodeName, $nodeOptions));
        }

        $headerFooterOptions = $sheet->getHeaderFooterOptions();
        if ($headerFooterOptions !== []) {
            $str = '';
            foreach ($headerFooterOptions as $nodeName => $nodeValue) {
                if (in_array($nodeName, ['oddHeader', 'evenHeader', 'firstHeader', 'oddFooter', 'evenFooter', 'firstFooter']) && !empty($nodeValue)) {
                    $str .= "<$nodeName>" . self::xmlSpecialChars($nodeValue) . "</$nodeName>";
                }
            }
            if ($str) {
                $str = sprintf(
                    '<headerFooter differentFirst="%s" differentOddEven="%s">',
                    empty($headerFooterOptions['differentFirst']) ? 'false' : 'true',
                    empty($headerFooterOptions['differentOddEven']) ? 'false' : 'true',
                ) . $str . '</headerFooter>';
            }
            else {
                $str = sprintf(
                        '<headerFooter differentFirst="%s" differentOddEven="%s"/>',
                        empty($headerFooterOptions['differentFirst']) ? 'false' : 'true',
                        empty($headerFooterOptions['differentOddEven']) ? 'false' : 'true',
                    );
            }
            $sheet->fileWriter->write($str);
        }

        // must be last tags
        foreach ($sheet->getDrawingOptions() as $nodeName => $nodeOptions) {
            $sheet->fileWriter->write($this->_makeTag($nodeName, $nodeOptions));
        }

        // <extLst> is the last element of the worksheet
        if ($extValidations || $extConditional) {
            $formulaConverter = [$this->excel->formulaConverter , 'normalize'];
            $sheet->fileWriter->write('<extLst>');
            if ($extConditional) {
                $dxfs = $this->excel->getStyleDxfs();
                $sheet->fileWriter->write('<ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">'
                    . '<x14:conditionalFormattings>');
                foreach ($extConditional as $priority => $cond) {
                    $sheet->fileWriter->write($cond->toExtXml($priority, $dxfs[$cond->getDxfId()] ?? '<dxf/>', $formulaConverter));
                }
                $sheet->fileWriter->write('</x14:conditionalFormattings></ext>');
            }
            if ($extValidations) {
                $sheet->fileWriter->write('<ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">'
                    . '<x14:dataValidations xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main" count="' . count($extValidations) . '">');
                foreach ($extValidations as $validation) {
                    $sheet->fileWriter->write($validation->toExtXml($formulaConverter));
                }
                $sheet->fileWriter->write('</x14:dataValidations></ext>');
            }
            $sheet->fileWriter->write('</extLst>');
        }

        $sheet->fileWriter->write('</worksheet>');
        $sheet->fileWriter->flush(true);

        $headWriter = $this->_writeSheetHead($sheet);
        $headWriter->appendFileWriter($sheet->fileWriter, $this->makeTempFile(null, 'xl/worksheets/' . $sheet->xmlName));;

        $sheet->fileWriter->close();
        $sheet->close = true;

        $sheet->resetFileWriter($headWriter);
    }

    /**
     * @param $formula
     * @param $baseAddress
     *
     * @return string
     */
    protected function _convertFormula($formula, $baseAddress): string
    {
        return call_user_func([$this->excel->formulaConverter , 'normalize'], $formula, $baseAddress);
    }

    /**
     * Detects the cell type of a pre-calculated formula result
     * Returns the type attribute (may be empty for numbers) and the value for the <v> tag
     *
     * @param mixed $result
     *
     * @return array
     */
    protected static function _formulaResult($result): array
    {
        if (is_bool($result)) {
            return [' t="b"', (int)$result];
        }
        if (is_int($result)) {
            return ['', $result];
        }
        if (is_float($result)) {
            return ['', self::floatStr($result)];
        }
        if (is_string($result)) {
            if (isset(self::ERROR_VALUES[$result])) {
                return [' t="e"', $result];
            }
            // numbers with leading zeros are texts, not numbers
            if (is_numeric($result) && ($result === '0' || $result[0] !== '0' || $result[1] === '.')) {
                return ['', $result];
            }

            return [' t="str"', self::xmlEscapedString($result)];
        }

        return [' t="str"', self::xmlEscapedString((string)$result)];
    }

    /** @internal Keep custom _writeCell implementations and their original arguments. */
    public function _writePreparedDateCell(FileWriter $file, int $rowNumber, int $colNumber, $value,
        $numFormatType, ?int $cellStyleIdx, PreparedDateTime $date)
    {
        $previous = $this->preparedDateTime;
        $this->preparedDateTime = [$rowNumber, $colNumber, $date];
        try {
            $this->_writeCell($file, $rowNumber, $colNumber, $value, $numFormatType, $cellStyleIdx);
        }
        finally {
            $this->preparedDateTime = $previous;
        }
    }

    /**
     * @param FileWriter $file
     * @param int $rowNumber
     * @param int $colNumber
     * @param mixed $value
     * @param mixed $numFormatType
     * @param int|null $cellStyleIdx
     */
    public function _writeCell(FileWriter $file, int $rowNumber, int $colNumber, $value, $numFormatType, ?int $cellStyleIdx = 0)
    {
        static $colLetters = [];

        $colLetter = $colLetters[$colNumber] ?? ($colLetters[$colNumber] = Helper::colLetter($colNumber));
        $cellName = $colLetter ? $colLetter . $rowNumber : '';

        if ($cellStyleIdx) {
            $attr = 'r="' . $cellName . '" s="' . $cellStyleIdx . '"';
        }
        else {
            $attr = 'r="' . $cellName . '"';
        }
        if (is_array($value) && isset($value['value'])) {
            if (!empty($value['attr'])) {
                foreach ($value['attr'] as $attrName => $attrValue) {
                    $attr .= ' ' . $attrName . '="' . $attrValue . '"';
                }
            }
            $value = $value['value'];
        }

        if (is_array($value) && isset($value['shared_index'])) {
            $file->write('<c ' . $attr . ' t="s"><v>' . $value['shared_index'] . '</v></c>');
        }
        elseif (is_array($value) && !empty($value[0]) && is_string($value[0]) && $value[0][0] === '=' && array_key_exists(1, $value)) {
            // formula & value
            $formula = self::xmlSpecialChars($this->_convertFormula($value[0], [$rowNumber, $colNumber]));
            if ($value[1] === null) {
                // there is no pre-calculated result, Excel will calculate it
                $file->write('<c ' . $attr . '><f>' . $formula . '</f></c>');
            }
            else {
                [$resultType, $resultValue] = self::_formulaResult($value[1]);
                $file->write('<c ' . $attr . $resultType . '>' . '<f>' . $formula . '</f>' . '<v>' . $resultValue . '</v>' . '</c>');
            }
        }
        elseif ($value && is_string($value) && $value[0] === '=' && $this->autoDetectFormula) {
            // formula
            $value = $this->_convertFormula($value, [$rowNumber, $colNumber]);
            $file->write('<c ' . $attr . '><f>' . self::xmlSpecialChars($value) . '</f></c>');
        }
        elseif (is_bool($value)) {
            $file->write('<c ' . $attr . ' t="b"><v>' . (int)$value . '</v></c>');
        }
        elseif ($value instanceof RichText) {
            $sharedStrIndex = $this->excel->addSharedString($value->outXml(), true);
            $file->write('<c ' . $attr . ' t="s"><v>' . $sharedStrIndex . '</v></c>');
        }
        elseif (!is_scalar($value) && !($value instanceof \DateTimeInterface && ($numFormatType === 'n_date' || $numFormatType === 'n_datetime'))) {
            $file->write('<c ' . $attr . '/>');
        }
        elseif ($numFormatType === 'n_shared_string') {
            $file->write('<c ' . $attr . ' t="s"><v>' . $value . '</v></c>');
        }
        elseif ($value === '') {
            $file->write('<c ' . $attr . ' t="inlineStr"><is><t xml:space="preserve"></t></is></c>');
        }
        elseif ($numFormatType === 'n_string' || ($numFormatType === 'n_numeric' && !is_numeric($value))) {
            $file->write('<c ' . $attr . ' t="inlineStr"><is><t xml:space="preserve">' . self::xmlEscapedString($value) . '</t></is></c>');
        }
        else {
            if ($numFormatType === 'n_date' || $numFormatType === 'n_datetime') {
                $dateWithLocale = $cellStyleIdx && isset($this->excel)
                    && $this->excel->styleManager->getDateStyleWithLocale($cellStyleIdx) !== [];
                $prepared = $this->preparedDateTime;
                if ($prepared !== null && $prepared[0] === $rowNumber && $prepared[1] === $colNumber
                    && ($prepared[2]->sourceValue === $value || ($value instanceof \DateTime && $prepared[2]->sourceValue == $value))
                    && $prepared[2]->dateWithLocale === $dateWithLocale
                    && $prepared[2]->timezone === date_default_timezone_get()) {
                    $dateValue = $prepared[2]->serial;
                }
                else {
                    $dateValue = PreparedDateTime::convert($value, $dateWithLocale);
                }
                if ($dateValue === false) {
                    if ($dateWithLocale && is_string($value)) {
                        $file->write('<c ' . $attr . ' t="inlineStr"><is><t xml:space="preserve">' . self::xmlEscapedString($value) . '</t></is></c>');
                        return;
                    }
                    $numFormatType = 'n_auto';
                    if ($value instanceof \DateTimeInterface) {
                        $value = $value->getTimestamp();
                    }
                }
                elseif ($dateWithLocale) {
                    // Retain time fractions and the original precision of numeric strings.
                    $numFormatType = 'n_numeric';
                    $value = is_numeric($value) ? $value : $dateValue;
                }
                else {
                    $value = $dateValue;
                }
            }
            if ($numFormatType === 'n_date') {
                //$file->write('<c ' . $attr . ' t="n"><v>' . (int)self::convertDateTime($value) . '</v></c>');
                $file->write('<c ' . $attr . '><v>' . (int)$value . '</v></c>');
            }
            elseif ($numFormatType === 'n_datetime') {
                $file->write('<c ' . $attr . ' t="n"><v>' . self::floatStr($value) . '</v></c>');
            }
            elseif ($numFormatType === 'n_error') {
                $file->write('<c ' . $attr . ' t="e"><v>' . $value . '</v></c>');
            }
            elseif ($numFormatType === 'n_numeric') {
                if (!is_int($value) && !is_float($value)) {
                    $value = self::xmlSpecialChars($value);
                }
                elseif (is_float($value)) {
                    $value = self::floatStr($value);
                }
                $file->write('<c ' . $attr . ' ><v>' . $value . '</v></c>');//int,float,currency
            }
            elseif ($numFormatType === 'n_auto') {
                if ($this->autoConvertNumber) {
                    //auto-detect unknown types
                    if (!is_string($value) || $value === '0' || ($value[0] !== '0' && preg_match('/^\d+$/', $value)) || preg_match("/^-?(0|[1-9]\d*)(\.\d+)?$/", $value)) {
                        $isStr = false;
                    }
                    else {
                        $isStr = true;
                    }
                    if (!$isStr && is_string($value) && strlen(ltrim(preg_replace('/[^0-9].*$/', '', ltrim($value, '+-')), '0')) > self::MAX_SIGNIFICANT_DIGITS) {
                        // Excel keeps 15 significant digits only, so a longer number (an ID, a barcode, a card number)
                        // would be silently rounded - keep it as a text instead
                        $isStr = true;
                    }
                }
                else {
                    $isStr = is_string($value);
                }
                if (!$isStr) {
                    $file->write('<c ' . $attr . ' t="n"><v>' . (is_float($value) ? self::floatStr($value) : $value) . '</v></c>');//int,float,currency
                }
                else {
                    if ($value[0] === '\\' && $this->autoDetectFormula && (strpos($value, '\=') === 0 || strpos($value, '\\\\=') === 0)) {
                        $value = substr($value, 1);
                    }
                    $valueStr = self::xmlEscapedString($value);
                    if ($this->sharedString) {
                        $sharedStrIndex = $this->excel->addSharedString($valueStr);
                        $file->write('<c ' . $attr . ' t="s"><v>' . $sharedStrIndex . '</v></c>');
                    }
                    else {
                        $file->write('<c ' . $attr . ' t="inlineStr"><is><t xml:space="preserve">' . $valueStr . '</t></is></c>');
                    }
                }
            }
        }
    }

    /**
     * @param array|null $border
     * @param string $side
     *
     * @return string
     */
    protected function _makeBorderSideTag(?array $border, string $side): string
    {
        if (empty($border[$side]) || empty($border[$side]['style'])) {
            $tag = "<$side/>";
        }
        elseif (empty($border[$side]['color'])) {
            $tag = "<$side style=\"" . $border[$side]['style'] . '"/>';
        }
        else {
            $tag = "<$side style=\"" . $border[$side]['style'] . '">';
            $tag .= '<color rgb="' . $border[$side]['color'] . '"/>';
            $tag .= "</$side>";
        }
        return $tag;
    }

    /**
     * @param array $borders
     *
     * @return string
     */
    protected function _makeBordersTag(array $borders): string
    {
        $tag = '<borders count="' . (count($borders)) . '">';
        foreach ($borders as $border) {
            $tag .= '<border diagonalDown="false" diagonalUp="false">';
            if (!$border) {
                $tag .= '<left/><right/><top/><bottom/>';
            }
            else {
                $tag .= $this->_makeBorderSideTag($border, 'left');
                $tag .= $this->_makeBorderSideTag($border, 'right');
                $tag .= $this->_makeBorderSideTag($border, 'top');
                $tag .= $this->_makeBorderSideTag($border, 'bottom');
            }
            $tag .= '<diagonal/>';
            $tag .= '</border>';
        }
        $tag .= '</borders>';

        return $tag;
    }

    /**
     * @return bool|string
     */
    protected function _writeStylesXML()
    {
        $schemaLinks = [
            'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"',
            //'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="x14ac x16r2 xr"',
            //'xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac"',
            //'xmlns:x16r2="http://schemas.microsoft.com/office/spreadsheetml/2015/02/main"',
            //'xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision"',
        ];

        $temporaryFilename = $this->makeTempFile(null, 'xl/styles.xml');
        $file = new FileWriter($temporaryFilename);
        if ($this->bufferLimit) {
            $file->setBufferLimit($this->bufferLimit);
        }
        $file->write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' . "\n");
        $links = implode("\n", $schemaLinks);
        $file->write("<styleSheet $links>");
        // cell styles, table styles, and pivot styles
        //$file->write('');

        //// +++++++++++
        //// <numFmts/>
        $numberFormats = $this->excel->getStyleNumberFormats();
        if (!$numberFormats) {
            $file->write('<numFmts count="0"/>');
        }
        else {
            $file->write('<numFmts count="' . count($numberFormats) . '">');
            foreach ($numberFormats as $num => $fmt) {
                if (is_array($fmt) && isset($fmt['tag'])) {
                    $file->write($fmt['tag']);
                }
                else {
                    $file->write('<numFmt numFmtId="' . $num . '" formatCode="' . self::xmlSpecialChars($fmt) . '" />');
                }
            }
            $file->write('</numFmts>');
        }

        //// +++++++++++
        //// <fonts/>
        $fonts = $this->excel->getStyleFonts();
        if (!$fonts) {
            $file->write('<fonts count="0"/>');
        }
        else {
            $file->write('<fonts count="' . count($fonts) . '">');
            foreach ($fonts as $font) {
                if (!empty($font)) {
                    $file->write($font['tag']);
                }
            }
            $file->write('</fonts>');
        }

        //// +++++++++++
        //// <fills/>
        $fills = $this->excel->getStyleFills();
        if (!$fills) {
            $file->write('<fills count="0"/>');
        }
        else {
            $file->write('<fills count="' . count($fills) . '">');
            foreach ($fills as $fill) {
                $file->write($fill['tag']);
            }
            $file->write('</fills>');
        }

        //// +++++++++++
        // <borders/>
        $borders = $this->excel->getStyleBorders();
        if (!$borders) {
            $file->write('<borders count="0"/>');
        }
        else {
            $file->write('<borders count="' . (count($borders)) . '">');
            foreach ($borders as $border) {
                $file->write($border['tag']);
            }
            $file->write('</borders>');
        }

        //// +++++++++++
        // <cellStyleXfs/>
        $cellStyleXfs = $this->excel->getStyleCellStyleXfs();
        if (!$cellStyleXfs) {
            $cellStyleXfs = [
                ['tag' => '<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>'],
            ];
        }
        $file->write('<cellStyleXfs count="' . count($cellStyleXfs) . '">');
        foreach ($cellStyleXfs as $cellStyleXf) {
            $file->write($cellStyleXf['tag']);
        }
        $file->write('</cellStyleXfs>');

        //// +++++++++++
        // <cellXfs/>
        $cellXfs = $this->excel->getStyleCellXfs();
        if (!$cellXfs) {
            $file->write('<cellXfs count="1">');
            $file->write('<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>');
            $file->write('</cellXfs>');
        }
        else {
            $file->write('<cellXfs count="' . count($cellXfs) . '">');
            foreach ($cellXfs as $cellXf) {
                if (isset($cellXf['tag'])) {
                    $file->write($cellXf['tag']);
                }
                else {
                    $alignmentAttr = '';
                    if (!empty($cellXf['format']['format-text-rotation'])) {
                        $alignmentAttr .= ' textRotation="' . $cellXf['format']['format-text-rotation'] . '"';
                    }
                    if (!empty($cellXf['format']['format-align-horizontal'])) {
                        $alignmentAttr .= ' horizontal="' . $cellXf['format']['format-align-horizontal'] . '"';
                    }
                    if (!empty($cellXf['format']['format-align-vertical'])) {
                        $alignmentAttr .= ' vertical="' . $cellXf['format']['format-align-vertical'] . '"';
                    }
                    if (!empty($cellXf['format']['format-text-wrap'])) {
                        $alignmentAttr .= ' wrapText="true"';
                    }
                    if (!empty($cellXf['format']['format-align-indent'])) {
                        $alignmentAttr .= ' indent="' . $cellXf['format']['format-align-indent'] . '"';
                    }

                    $xfId = $cellXf['_xf_id'] ?? 0;
                    $xfAttr = [
                        'borderId' => $cellXf['_border_id'],
                        'fillId' => $cellXf['_fill_id'],
                        'fontId' => $cellXf['_font_id'],
                        'numFmtId' => $cellXf['_num_fmt_id'],
                        'xfId' => $xfId,
                    ];

                    $xfAttr['applyFont'] = 'true';

                    $kids = [];
                    if ($alignmentAttr) {
                        $xfAttr['applyAlignment'] = 'true';
                        $kids[] = '<alignment ' . $alignmentAttr . '/>';
                    }
                    if (isset($cellXf['protection'])) {
                        $xfAttr['applyProtection'] = 'true';
                        if (isset($cellXf['protection']['protection-locked'])) {
                            $kids[] = '<protection locked="' . $cellXf['protection']['protection-locked'] . '"/>';
                        }
                        if (isset($cellXf['protection']['protection-hidden'])) {
                            $kids[] = '<protection hidden="' . $cellXf['protection']['protection-hidden'] . '"/>';
                        }
                    }

                    if (!empty($cellXf['_border_id'])) {
                        $xfAttr['applyBorder'] = 'true';
                    }

                    if ($kids) {
                        $file->write('<xf ' . self::tagAttributes($xfAttr) . '>');
                        $file->write(implode('', $kids));
                        $file->write('</xf>');
                    }
                    else {
                        $file->write('<xf ' . self::tagAttributes($xfAttr) . '/>');
                    }
                }
            }

            $file->write('</cellXfs>');
        }

        //// +++++++++++
        // <cellStyles/>
        $cellStyles = $this->excel->getStyleCellStyles();
        if (!$cellStyles) {
            $cellStyles = [
                ['tag' => '<cellStyle builtinId="0" customBuiltin="false" name="Normal" xfId="0"/>'],
                //['tag' => '<cellStyle builtinId="8" customBuiltin="false" name="Hyperlink" xfId="1" />'],
                //['tag' => '<cellStyle builtinId="3" customBuiltin="false" name="Comma" xfId="2"/>'],
                //['tag' => '<cellStyle builtinId="6" customBuiltin="false" name="Comma [0]" xfId="3"/>'],
                //['tag' => '<cellStyle builtinId="4" customBuiltin="false" name="Currency" xfId="4"/>'],
                //['tag' => '<cellStyle builtinId="7" customBuiltin="false" name="Currency [0]" xfId="5"/>'],
                //['tag' => '<cellStyle builtinId="5" customBuiltin="false" name="Percent" xfId="6"/>'],
            ];
        }
        $file->write('<cellStyles count="' . count($cellStyles) . '">');
        foreach ($cellStyles as $cellStyle) {
            $file->write($cellStyle['tag']);
        }
        $file->write('</cellStyles>');

        // <dxfs/>
        $dxfs = $this->excel->getStyleDxfs();
        if (!$dxfs) {
            $file->write('<dxfs count="0"/>');
        }
        else {
            $file->write('<dxfs count="' . count($dxfs) . '">');
            foreach ($dxfs as $dxf) {
                $file->write($dxf);
            }
            $file->write('</dxfs>');
        }

        //// +++++++++++
        // <tableStyles/>
        $tableStyles = $this->excel->getStyleTableStyles();
        if (!$dxfs) {
            $file->write('<tableStyles count="0"/>');
        }
        else {
            $file->write('<tableStyles count="' . count($tableStyles) . '">');
            foreach ($tableStyles as $tableStyle) {
                $file->write($tableStyle['tag']);
            }
            $file->write('</tableStyles>');
        }

        if ($this->excel->getStyleIndexedColors()) {
            $file->write('<colors><indexedColors>');
            foreach ($this->excel->getStyleIndexedColors() as $color) {
                $file->write('<rgbColor rgb="' . $color . '"/>');
            }
            $file->write('</indexedColors></colors>');
        }

        $file->write('</styleSheet>');
        $file->close();

        return $temporaryFilename;
    }

    /**
     * @param array|null $metadata
     *
     * @return string
     */
    protected function _buildAppXML(?array $metadata): string
    {
        $nameSpaces = [
            'xmlns' => 'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties',
            'xmlns:vt' => 'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes',
        ];
        $xmlText = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' . "\n";
        $xmlText .= '<Properties' . self::tagAttributes($nameSpaces) . '>';
        $xmlText .= '<TotalTime>0</TotalTime>';
        $xmlText .= '<Company>' . self::xmlSpecialChars($metadata['company'] ?? '') . '</Company>';
        $xmlText .= '<HyperlinksChanged>false</HyperlinksChanged>';
        $xmlText .= '</Properties>';

        return $xmlText;
    }

    /**
     * @param array|null $metadata
     *
     * @return string
     */
    protected function _buildCoreXML(?array $metadata): string
    {
        $coreXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' . "\n";
        $coreXml .= '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">';
        $coreXml .= '<dcterms:created xsi:type="dcterms:W3CDTF">' . date("Y-m-d\TH:i:s.00\Z") . '</dcterms:created>';//$dateTime = '2014-10-25T15:54:37.00Z';
        $coreXml .= '<dc:title>' . self::xmlSpecialChars($metadata['title'] ?? '') . '</dc:title>';
        $coreXml .= '<dc:subject>' . self::xmlSpecialChars($metadata['subject'] ?? '') . '</dc:subject>';
        $coreXml .= '<dc:creator>' . self::xmlSpecialChars($metadata['author'] ?? '') . '</dc:creator>';
        if (!empty($metadata['keywords'])) {
            $coreXml .= '<cp:keywords>' . self::xmlSpecialChars(implode(", ", (array)$metadata['keywords'])) . '</cp:keywords>';
        }
        $coreXml .= '<dc:description>' . self::xmlSpecialChars($metadata['description'] ?? '') . '</dc:description>';
        $coreXml .= '<cp:revision>0</cp:revision>';
        $coreXml .= '</cp:coreProperties>';

        return $coreXml;
    }

    /**
     * @param array $relationShips
     *
     * @return string
     */
    protected function _buildRelationshipsXML(array $relationShips): string
    {
        $xmlText = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' . "\n";
        $xmlText .= '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">';
        $rId = 1;
        foreach ($relationShips['override'] as $relItem => $relData) {
            if (!empty($relData['rel']) && $relData['rel'] === 'root') {
                $relId = 'rId' . ($rId++);
                $xmlText .= '<Relationship Id="' . $relId . '" Type="' . $relData['schema'] . '" Target="' . $relItem . '"/>';
            }
        }
        $xmlText .= '</Relationships>';

        return $xmlText;
    }

    /**
     * @param Excel $excel
     *
     * @return string
     */
    protected function _buildWorkbookXML(Excel $excel): string
    {
        $nameSpaces = [
            'xmlns' => 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
            'xmlns:r' => 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
        ];
        $sheets = $excel->getSheets();
        $xmlText = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' . "\n";
        $xmlText .= '<workbook' . self::tagAttributes($nameSpaces) . '>';
        $xmlText .= '<fileVersion appName="xl" lastEdited="4" lowestEdited="4" rupBuild="4505"/>';
        $xmlText .= '<workbookPr date1904="false"/>';
        if ($options = $excel->getProtection()) {
            $xmlText .= '<workbookProtection' . self::tagAttributes($options) . '/>';
        }

        $xmlText .= '<bookViews>';
        foreach ($excel->getBookViews() as $workbookView) {
            $xmlText .= '<workbookView' . self::tagAttributes($workbookView) . '/>';
        }
        $xmlText .= '</bookViews>';

        $xmlText .= '<sheets>';
        foreach ($sheets as $sheet) {
            $xmlText .= '<sheet name="' . self::xmlSpecialChars($sheet->sanitizedSheetName) . '" sheetId="' . $sheet->index . '" state="' . $sheet->state . '" r:id="' . $sheet->relId . '"/>';
        }
        $xmlText .= '</sheets>';

        $definedNames = $excel->getDefinedNames();
        if ($definedNames) {
            $xmlText .= '<definedNames>';
            foreach ($definedNames as $item) {
                $xmlText .= '<definedName ' . self::tagAttributes($item['_attr']) . '>' . self::xmlSpecialChars($item['_value']) . '</definedName>';
            }
            $xmlText .= '</definedNames>';
        }
        else {
            $xmlText .= '<definedNames/>';
        }

        $xmlText .= '<calcPr calcId="0" calcMode="auto"/>';
        $xmlText .= '</workbook>';

        return $xmlText;
    }

    /**
     * Сontents of /xl/_rels/workbook.xml.rels
     *
     * @param array $relationShips
     *
     * @return string
     */
    protected function _buildWorkbookRelsXML(array $relationShips): string
    {
        $xmlText = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' . "\n";
        $xmlText .= '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">';

        foreach ($relationShips['override'] as $relItem => $relData) {
            if (!empty($relData['rel']) && $relData['rel'] === 'workbook') {
                $xmlText .= '<Relationship Id="' . $relData['r_id'] . '" Type="' . $relData['schema'] . '" Target="' . substr($relItem, 3) . '"/>';
            }
        }

        $xmlText .= '</Relationships>';

        return $xmlText;
    }

    /**
     * Contents of /[Content_Types].xml
     *
     * @param array $relationShips
     *
     * @return string
     */
    protected function _buildContentTypesXML(array $relationShips): string
    {
        $xmlText = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' . "\n";
        $xmlText .= '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">';

        foreach ($relationShips as $tag => $tagSet) {
            foreach ($tagSet as $name => $data) {
                if ($tag === 'default') {
                    $xmlText .= '<Default Extension="' . $name . '" ContentType="' . $data['content_type'] . '"/>';
                }
                elseif ($tag === 'override') {
                    $xmlText .= '<Override PartName="/' . $name . '" ContentType="' . $data['content_type'] . '"/>';
                }
            }
        }

        $xmlText .= '</Types>';

        return $xmlText;
    }

    /**
     * @return string
     */
    protected function _buildThemeXML(): string
    {
        return '';
    }

    /**
     * @see http://msdn.microsoft.com/en-us/library/aa365247%28VS.85%29.aspx
     *
     * @param $filename
     *
     * @return string
     */
    public static function sanitizeFilename($filename): string
    {
        $nonPrinting = array_map('chr', range(0, 31));
        $invalidChars = ['<', '>', '?', '"', ':', '|', '\\', '/', '*', '&'];
        $allInvalids = array_merge($nonPrinting, $invalidChars);

        return str_replace($allInvalids, "", $filename);
    }

    /**
     * @param $sheetName
     *
     * @return string
     */
    public static function sanitizeSheetName($sheetName): string
    {
        static $badChars  = '\\/?*:[]';
        static $goodChars = '        ';

        $sheetName = strtr($sheetName, $badChars, $goodChars);
        $sheetName = mb_substr($sheetName, 0, 31);
        $sheetName = trim(trim(trim($sheetName), "'"));//trim before and after trimming single quotes

        if ($sheetName === '') {
            return 'Sheet' . ((mt_rand() % 900) + 100);
        }
        if (strcasecmp($sheetName, 'History') === 0) {
            // "History" is reserved by Excel (the change history sheet of a shared workbook)
            $sheetName .= '_';
        }

        return $sheetName;
    }

    /**
     * @param $val
     *
     * @return string
     */
    public static function xmlSpecialChars($val): string
    {
        //note, bad chars does not include \t\n\r (\x09\x0a\x0d)
        static $badChars = "\x00\x01\x02\x03\x04\x05\x06\x07\x08\x0b\x0c\x0e\x0f\x10\x11\x12\x13\x14\x15\x16\x17\x18\x19\x1a\x1b\x1c\x1d\x1e\x1f\x7f";
        static $goodChars = "                              ";

        return strtr(htmlspecialchars($val, ENT_QUOTES | ENT_XML1 | ENT_SUBSTITUTE, 'UTF-8'), $badChars, $goodChars);//strtr appears to be faster than str_replace
    }

    /**
     * Escapes a text value of a cell (ST_Xstring)
     *
     * Characters that XML cannot carry as is are encoded as "_xHHHH_" instead of being replaced with a space,
     * so Excel restores them when the file is read. CR (\r) is encoded too, otherwise an XML parser
     * normalizes it and the character is lost. A literal "_xHHHH_" in the source is escaped as "_x005F_xHHHH_"
     *
     * @param $val
     *
     * @return string
     */
    public static function xmlEscapedString($val): string
    {
        //note, bad chars does not include \t\n (\x09\x0a) - they are valid in XML and survive a round trip
        static $badChars = "\x00\x01\x02\x03\x04\x05\x06\x07\x08\x0b\x0c\x0d\x0e\x0f\x10\x11\x12\x13\x14\x15\x16\x17\x18\x19\x1a\x1b\x1c\x1d\x1e\x1f\x7f";

        $val = (string)$val;
        if ($val === '') {
            return '';
        }
        // a value longer than the limit of Excel is truncated, as Excel itself does on input -
        // a longer text does not break the XML but makes the whole file unreadable for Excel.
        // isset() on the byte offset is a cheap pre-check: a shorter string cannot exceed the limit
        if (isset($val[self::MAX_CELL_LENGTH]) && mb_strlen($val) > self::MAX_CELL_LENGTH) {
            $val = mb_substr($val, 0, self::MAX_CELL_LENGTH);
        }
        // most values contain neither a control character nor a "_xHHHH_" literal, do not pay for them
        $badChar = (strpbrk($val, $badChars) !== false);
        if ($badChar || strpos($val, '_x') !== false) {
            $val = Helper::escapeString($val, $badChar);
            if (strpos($val, "\x7f") !== false) {
                // DEL is valid in XML, but xmlSpecialChars() replaces it with a space, so encode it too
                $val = str_replace("\x7f", '_x007F_', $val);
            }
        }

        return self::xmlSpecialChars($val);
    }

    /**
     * //thanks to Excel::Writer::XLSX::Worksheet.pm (perl)
     *
     * @param mixed $dateInput
     *
     * @return float|bool
     */
    public static function convertDateTime($dateInput)
    {
        if (is_string($dateInput) && preg_match('#^\s*1900[-/]0?2[-/]29(?:[\sT]+(\d{1,2}):(\d{2})(?::(\d{2}))?)?\s*$#', $dateInput, $m)) {
            // Excel has a non-existent 29.02.1900 (serial 60), PHP normalizes such a date to 1900-03-01,
            // so this day must be caught before strtotime()
            $seconds = isset($m[1]) ? ((int)$m[1] / 24 + (int)$m[2] / 1440 + (int)($m[3] ?? 0) / 86400) : 0;

            return 60 + $seconds;
        }
        if (is_int($dateInput) || (is_string($dateInput) && preg_match('/^\d+$/', $dateInput))) {
            // date as timestamp
            $time = (int)$dateInput;
        }
        elseif (preg_match('/^(\d+:\d{1,2})(:\d{1,2})?$/', $dateInput, $matches)) {
            // time only
            $time = strtotime('1900-01-00 ' . $matches[1] . ($matches[2] ?? ':00'));
        }
        elseif (is_string($dateInput) && $dateInput && $dateInput[0] >= '0' && $dateInput[0] <= '9') {
            //starts with a digit
            $time = strtotime($dateInput);
        }
        else {
            return false;
        }

        if ($time !== false && preg_match('/(\d{4})-(\d{2})-(\d{2})\s(\d+):(\d{2}):(\d{2})/', date('Y-m-d H:i:s', $time), $matches)) {
            [$junk, $year, $month, $day, $hour, $min, $sec] = $matches;
            $seconds = $sec / 86400 + $min / 1440 + $hour / 24;
        }
        else {
            // wrong data/time string
            return false;
        }

        //using 1900 as epoch, not 1904, ignoring 1904 special case

        # Special cases for Excel.
        if ("$year-$month-$day" === '1899-12-31') {
            return $seconds;
        }    # Excel 1900 epoch
        if ("$year-$month-$day" === '1900-01-00') {
            return $seconds;
        }    # Excel 1900 epoch
        if ("$year-$month-$day" === '1900-02-29') {
            return 60 + $seconds;
        }    # Excel false leap day

        # We calculate the date by calculating the number of days since the epoch
        # and adjust for the number of leap days. We calculate the number of leap
        # days by normalising the year in relation to the epoch. Thus the year 2000
        # becomes 100 for 4 and 100 year leap days and 400 for 400 year leap days.
        $epoch = 1900;
        $offset = 0;
        $norm = 300;
        $range = $year - $epoch;

        # Set month days and check for leap year.
        $leap = (($year % 400 === 0) || (($year % 4 === 0) && ($year % 100))) ? 1 : 0;
        $mdays = [31, ($leap ? 29 : 28), 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];

        # Some boundary checks
        if ($year !== 0 || $month !== 0 || $day !== 0) {
            if ($year < $epoch || $year > 9999) {
                // wrong year
                return false;
            }
            if ($month < 1 || $month > 12) {
                // wrong month
                return false;
            }
            if ($day < 1 || $day > $mdays[$month - 1]) {
                // wrong day
                return false;
            }
        }

        # Accumulate the number of days since the epoch.
        $days = $day;    # Add days for current month
        $days += array_sum(array_slice($mdays, 0, $month - 1));    # Add days for past months
        $days += $range * 365;                      # Add days for past years
        $days += (int)(($range) / 4);             # Add leapdays
        $days -= (int)(($range + $offset) / 100); # Subtract 100 year leapdays
        $days += (int)(($range + $offset + $norm) / 400);  # Add 400 year leapdays
        $days -= $leap;                                      # Already counted above

        # Adjust for Excel erroneously treating 1900 as a leap year.
        if ($days > 59) {
            $days++;
        }

        return $days + $seconds;
    }
}

// EOF

<?php

namespace Kolay\XlsxStream\Tests\Writers;

use Kolay\XlsxStream\Sinks\FileSink;
use Kolay\XlsxStream\Templates\Template;
use Kolay\XlsxStream\Tests\TestCase;
use Kolay\XlsxStream\Writers\SinkableXlsxWriter;

/**
 * Every ZIP entry must carry the same modification time in its local file
 * header and in its central-directory record.
 *
 * Before 3.5.1 the writer read the clock twice per entry: a sheet took one
 * time when it opened and another when it finished, and a static or copied
 * entry read it twice a few microseconds apart. Whenever the two reads fell
 * on different sides of a 2-second DOS-time boundary — nearly every large
 * export — the copies disagreed. Excel and LibreOffice do not care, but
 * strict readers do: zip-rs (and so calamine, the standard Rust reader)
 * rejects the archive with "last modified time mismatch".
 *
 * The clock below jumps an hour on every read, so any entry that still reads
 * it twice is caught deterministically.
 */
class ZipTimestampConsistencyTest extends TestCase
{
    /** @var list<string> */
    private array $files = [];

    protected function tearDown(): void
    {
        foreach ($this->files as $f) {
            @unlink($f);
        }
        parent::tearDown();
    }

    private function tempFile(): string
    {
        return $this->files[] = sys_get_temp_dir().'/kxs-ts-'.uniqid('', true).'.xlsx';
    }

    private function writerWithRunawayClock(string $path): SinkableXlsxWriter
    {
        return new class (new FileSink($path)) extends SinkableXlsxWriter {
            private int $clock = 1_700_000_000;

            protected function now(): int
            {
                return $this->clock += 3600;
            }
        };
    }

    /**
     * @return array<string, array{local: array{int, int}, central: array{int, int}}>
     */
    private function entryTimes(string $path): array
    {
        $zip = file_get_contents($path);
        $eocd = strrpos($zip, "PK\x05\x06");
        $this->assertNotFalse($eocd);
        $count = unpack('v', substr($zip, $eocd + 10, 2))[1];
        $p = unpack('V', substr($zip, $eocd + 16, 4))[1];

        $times = [];
        for ($i = 0; $i < $count; $i++) {
            $cd = unpack('Vsig/vmade/vneed/vflags/vmethod/vtime/vdate/Vcrc/Vcsize/Vusize/vnlen/velen/vclen/vdisk/vint/Vext/Voffset', substr($zip, $p, 46));
            $name = substr($zip, $p + 46, $cd['nlen']);
            $lh = unpack('Vsig/vneed/vflags/vmethod/vtime/vdate', substr($zip, $cd['offset'], 14));
            $this->assertSame(0x04034b50, $lh['sig'], "local header of {$name}");
            $times[$name] = ['local' => [$lh['time'], $lh['date']], 'central' => [$cd['time'], $cd['date']]];
            $p += 46 + $cd['nlen'] + $cd['elen'] + $cd['clen'];
        }

        return $times;
    }

    private function assertConsistent(string $path): void
    {
        $times = $this->entryTimes($path);
        $this->assertNotEmpty($times);
        foreach ($times as $name => $t) {
            $this->assertSame($t['local'], $t['central'], "local header and central directory disagree on the time of {$name}");
        }
    }

    public function test_classic_writer_entries_agree_even_when_the_clock_moves(): void
    {
        $path = $this->tempFile();
        $w = $this->writerWithRunawayClock($path);
        $w->withRandomAccessIndex(every: 50);
        $w->setBufferFlushInterval(10);
        $w->startFile(['id', 'name']);
        for ($i = 1; $i <= 120; $i++) {
            $w->writeRow([$i, "row {$i}"]);
        }
        $w->newSheet('Second', ['k']);
        $w->writeRow(['v']);
        $w->finishFile();

        $this->assertConsistent($path);
        $this->assertArrayHasKey('xl/worksheets/sheet2.xml', $this->entryTimes($path));
    }

    public function test_template_mode_copied_entries_agree_even_when_the_clock_moves(): void
    {
        $templatePath = $this->tempFile();
        $t = new SinkableXlsxWriter(new FileSink($templatePath));
        $t->startFile(['name', 'amount']);
        $t->writeRow(['sample', 1.5]);
        $t->finishFile();

        $path = $this->tempFile();
        $w = $this->writerWithRunawayClock($path);
        $w->useTemplate(Template::open($templatePath));
        $w->sheet('Report', dataStartRow: 2);
        for ($i = 1; $i <= 30; $i++) {
            $w->writeRow(["n{$i}", $i * 2.5]);
        }
        $w->finishFile();

        $this->assertConsistent($path);
    }
}

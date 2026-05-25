import {
  BadRequestException,
  Injectable,
  NotFoundException,
} from '@nestjs/common';
import { InjectRepository } from '@nestjs/typeorm';
import {
  existsSync,
  mkdirSync,
  unlinkSync,
  writeFileSync,
} from 'fs';
import { join } from 'path';
import { Repository } from 'typeorm';
import * as XLSX from 'xlsx';
import {
  ApiResponse,
  SiswaListResponse,
  SiswaResponse,
} from '../../common/api-response';

import { SiswaRequestDto } from '../../dto/siswa-request.dto';
import { SiswaEntity } from '../../entities/siswa.entity';
import { RabbitmqService } from '../rabbitmq/rabbitmq.service';

@Injectable()
export class SiswaService {
  constructor(
    @InjectRepository(SiswaEntity)
    private readonly siswaRepository: Repository<SiswaEntity>,
    private readonly rabbitmqService: RabbitmqService,
  ) {}

  private toResponse(entity: SiswaEntity): SiswaResponse {
    return {
      id: entity.id.toString(),
      namaLengkap: entity.namaLengkap,
      jurusan: entity.jurusan,
      nisn: entity.nisn,
      nis: entity.nis,
      kelas: entity.kelas,
      tanggalLahir: entity.tanggalLahir,
      alamat: entity.alamat,
      noWaOrtu: entity.noWaOrtu,
      status: entity.status,
      raporFile: entity.raporFile,
      sklFile: entity.sklFile,
      ijazahFile: entity.ijazahFile,
    };
  }

  private parsePagination(
    value: string | undefined,
    fallback: number,
  ): number {
    const parsed = Number.parseInt(value ?? '', 10);

    return Number.isNaN(parsed) || parsed < 0
      ? fallback
      : parsed;
  }

  private requireCreateFields(dto: SiswaRequestDto) {
    const errors: string[] = [];

    if (!dto.namaLengkap?.trim()) {
      errors.push('namaLengkap: namaLengkap is required');
    }

    if (!dto.nisn?.trim()) {
      errors.push('nisn: nisn is required');
    }

    if (!dto.kelas?.trim()) {
      errors.push('kelas: kelas is required');
    }

    if (errors.length > 0) {
      throw new BadRequestException(errors.join('|'));
    }
  }

  private resolveSiswaSortColumn(sortBy?: string): string {
    if (sortBy === 'nama') {
      return 'siswa.nama_lengkap';
    }

    if (sortBy === 'nisn') {
      return 'siswa.nisn';
    }

    if (sortBy === 'kelas') {
      return 'siswa.kelas';
    }

    return 'siswa.id';
  }

  
  private buildExcel(rows: SiswaEntity[]): Buffer {
    const data = rows.map((row) => ({
      'Nama Lengkap': row.namaLengkap,
      NISN: row.nisn,
      NIS: row.nis,
      Kelas: row.kelas,
      Jurusan: row.jurusan,
      Status: row.status,
      'Tanggal Lahir': row.tanggalLahir,
      Alamat: row.alamat,
      'No WA Ortu': row.noWaOrtu,
    }));

    const worksheet = XLSX.utils.json_to_sheet(data);

    const workbook = XLSX.utils.book_new();

    XLSX.utils.book_append_sheet(
      workbook,
      worksheet,
      'Data Siswa',
    );

    return XLSX.write(workbook, {
      type: 'buffer',
      bookType: 'xlsx',
    });
  }

  async getAll(
    limitValue?: string,
    offsetValue?: string,
  ): Promise<ApiResponse<SiswaListResponse>> {
    const limit = this.parsePagination(limitValue, 10);
    const offset = this.parsePagination(offsetValue, 0);

    const siswaRows = await this.siswaRepository
      .createQueryBuilder('siswa')
      .orderBy('siswa.id', 'DESC')
      .skip(offset)
      .take(limit + 1)
      .getMany();

    const hasMore = siswaRows.length > limit;

    return {
      status: 'success',
      message: 'Berhasil mengambil data siswa',
      data: {
        siswa: siswaRows
          .slice(0, limit)
          .map((siswa) => this.toResponse(siswa)),
        limit,
        offset,
        hasMore,
      },
    };
  }

  async search(
    keyword?: string,
    sortBy?: string,
    order?: string,
    limitValue?: string,
    offsetValue?: string,
  ): Promise<ApiResponse<{ siswa: SiswaResponse[] }>> {
    const limit = this.parsePagination(limitValue, 10);
    const offset = this.parsePagination(offsetValue, 0);

    const sortDirection =
      order?.toLowerCase() === 'asc'
        ? 'ASC'
        : 'DESC';

    const query =
      this.siswaRepository.createQueryBuilder('siswa');

    if (keyword?.trim()) {
      query.where(
        `(siswa.nama_lengkap ILIKE :keyword
          OR siswa.nisn ILIKE :keyword)`,
        {
          keyword: `%${keyword.trim()}%`,
        },
      );
    }

    const siswaRows = await query
      .orderBy(
        this.resolveSiswaSortColumn(sortBy),
        sortDirection,
      )
      .skip(offset)
      .take(limit)
      .getMany();

    return {
      status: 'success',
      message: 'Berhasil mencari data',
      data: {
        siswa: siswaRows.map((siswa) =>
          this.toResponse(siswa),
        ),
      },
    };
  }

  async getById(
    id: string,
  ): Promise<ApiResponse<{ siswa: SiswaResponse }>> {
    // UUID -> jangan parseInt
    const siswa = await this.siswaRepository.findOne({
      where: { id },
    });

    if (!siswa) {
      throw new NotFoundException(
        'Siswa tidak ditemukan',
      );
    }

    return {
      status: 'success',
      message: 'Berhasil mengambil data',
      data: {
        siswa: this.toResponse(siswa),
      },
    };
  }

  async importExcel(
    file: Express.Multer.File,
  ): Promise<ApiResponse<{ inserted: number; skipped: number; errors: string[] }>> {
    console.log('=== IMPORT DEBUG ===');
    console.log('file:', file);
    console.log('mimetype:', file?.mimetype);
    console.log('originalname:', file?.originalname);
    console.log('buffer size:', file?.buffer?.length);
    if (!file) {
      throw new BadRequestException('File wajib diunggah');
    }

    const isExcel =
      file.mimetype === 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' ||
      file.mimetype === 'application/vnd.ms-excel' ||
      file.originalname.endsWith('.xlsx') ||
      file.originalname.endsWith('.xls');

    const isCsv =
      file.mimetype === 'text/csv' ||
      file.originalname.endsWith('.csv');

    if (!isExcel && !isCsv) {
      throw new BadRequestException('Hanya file Excel (.xlsx/.xls) atau CSV yang diperbolehkan');
    }

    let rows: Record<string, string>[] = [];

    try {
      if (isCsv) {
        // Parse CSV
        const buffer = file.buffer?.length ? file.buffer : require('fs').readFileSync(file.path);
        const workbook = XLSX.read(buffer, { type: 'buffer', raw: false });
        const sheet = workbook.Sheets[workbook.SheetNames[0]];
        rows = XLSX.utils.sheet_to_json(sheet, { defval: '' });
      } else {
        // Parse Excel — coba xlsx dulu, fallback ke xls
        const buffer = file.buffer?.length ? file.buffer : require('fs').readFileSync(file.path);
        const workbook = XLSX.read(buffer, {
          type: 'buffer',
          cellDates: true,
          raw: false,
        });
        const sheet = workbook.Sheets[workbook.SheetNames[0]];
        rows = XLSX.utils.sheet_to_json(sheet, { defval: '' });
      }
    } catch (error) {
      console.error('IMPORT ERROR', error);
      throw new BadRequestException(
        'File tidak dapat dibaca. Pastikan format file adalah .xlsx atau .csv yang valid',
      );
    }

    if (rows.length === 0) {
      throw new BadRequestException('File kosong atau tidak memiliki data');
    }

    let inserted = 0;
    let skipped = 0;
    const errors: string[] = [];

    for (let i = 0; i < rows.length; i++) {
      const row = rows[i];
      const rowNum = i + 2;

      const namaLengkap  = String(row['Nama Lengkap'] ?? row['namaLengkap'] ?? '').trim();
      const nisn         = String(row['NISN'] ?? row['nisn'] ?? '').trim();
      const nis          = String(row['NIS'] ?? row['nis'] ?? '').trim();
      const kelas        = String(row['Kelas'] ?? row['kelas'] ?? '').trim();
      const jurusan      = String(row['Jurusan'] ?? row['jurusan'] ?? '').trim();
      const status       = String(row['Status'] ?? row['status'] ?? 'aktif').trim();
      const tanggalLahir = String(row['Tanggal Lahir'] ?? row['tanggalLahir'] ?? '').trim();
      const alamat       = String(row['Alamat'] ?? row['alamat'] ?? '').trim();
      const noWaOrtu     = String(row['No WA Ortu'] ?? row['noWaOrtu'] ?? '').trim();

      if (!namaLengkap || !nisn || !kelas) {
        errors.push(`Baris ${rowNum}: namaLengkap, nisn, kelas wajib diisi`);
        skipped++;
        continue;
      }

      const existing = await this.siswaRepository.findOne({ where: { nisn } });
      if (existing) {
        errors.push(`Baris ${rowNum}: NISN ${nisn} sudah ada, dilewati`);
        skipped++;
        continue;
      }

      try {
        const entity = this.siswaRepository.create({
          namaLengkap,
          nisn,
          nis,
          kelas,
          jurusan,
          status: status || 'aktif',
          tanggalLahir,
          alamat,
          noWaOrtu,
          raporFile: null,
          sklFile: null,
          ijazahFile: null,
        });
        await this.siswaRepository.save(entity);
        inserted++;
      } catch {
        errors.push(`Baris ${rowNum}: Gagal menyimpan data`);
        skipped++;
      }
    }

    return {
      status: 'success',
      message: `Import selesai: ${inserted} ditambahkan, ${skipped} dilewati`,
      data: { inserted, skipped, errors },
    };
  }

  async create(
    dto: SiswaRequestDto,
  ): Promise<ApiResponse<{ siswa: SiswaResponse }>> {
    this.requireCreateFields(dto);

    const entity = this.siswaRepository.create({
      namaLengkap: dto.namaLengkap?.trim() ?? '',
      jurusan: dto.jurusan?.trim() ?? '',
      nisn: dto.nisn?.trim() ?? '',
      nis: dto.nis?.trim() ?? '',
      kelas: dto.kelas?.trim() ?? '',
      tanggalLahir: dto.tanggalLahir?.trim() ?? '',
      alamat: dto.alamat?.trim() ?? '',
      noWaOrtu: dto.noWaOrtu?.trim() ?? '',
      status: dto.status?.trim() || 'aktif',
      raporFile: dto.raporFile ?? null,
      sklFile: dto.sklFile ?? null,
      ijazahFile: dto.ijazahFile ?? null,
    });

    const saved =
      await this.siswaRepository.save(entity);

    await this.rabbitmqService.publishEvent(
      'siswa.created',
      {
        siswaId: saved.id.toString(),
        namaLengkap: saved.namaLengkap,
        nisn: saved.nisn,
        kelas: saved.kelas,
      },
    );

    return {
      status: 'success',
      message: 'Berhasil menambah siswa',
      data: {
        siswa: this.toResponse(saved),
      },
    };
  }

  async update(
    id: string,
    dto: SiswaRequestDto,
  ): Promise<ApiResponse<{ message: string }>> {
    // UUID -> jangan parseInt
    const siswa = await this.siswaRepository.findOne({
      where: { id },
    });

    if (!siswa) {
      throw new NotFoundException(
        'Siswa tidak ditemukan',
      );
    }

    siswa.namaLengkap =
      dto.namaLengkap?.trim() ??
      siswa.namaLengkap;

    siswa.jurusan =
      dto.jurusan?.trim() ??
      siswa.jurusan;

    siswa.nisn =
      dto.nisn?.trim() ??
      siswa.nisn;

    siswa.nis =
      dto.nis?.trim() ??
      siswa.nis;

    siswa.kelas =
      dto.kelas?.trim() ??
      siswa.kelas;

    siswa.tanggalLahir =
      dto.tanggalLahir?.trim() ??
      siswa.tanggalLahir;

    siswa.alamat =
      dto.alamat?.trim() ??
      siswa.alamat;

    siswa.noWaOrtu =
      dto.noWaOrtu?.trim() ??
      siswa.noWaOrtu;

    siswa.status =
      dto.status?.trim() ??
      siswa.status;

    siswa.raporFile =
      dto.raporFile ??
      siswa.raporFile;

    siswa.sklFile =
      dto.sklFile ??
      siswa.sklFile;

    siswa.ijazahFile =
      dto.ijazahFile ??
      siswa.ijazahFile;

    const saved =
      await this.siswaRepository.save(siswa);

    await this.rabbitmqService.publishEvent(
      'siswa.updated',
      {
        siswaId: saved.id.toString(),
        namaLengkap: saved.namaLengkap,
        nisn: saved.nisn,
        kelas: saved.kelas,
      },
    );

    return {
      status: 'success',
      message: 'Berhasil mengubah data',
      data: {
        message: 'Siswa berhasil diupdate',
      },
    };
  }

  async delete(
    id: string,
  ): Promise<ApiResponse<{ message: string }>> {
    // UUID -> jangan parseInt
    const siswa = await this.siswaRepository.findOne({
      where: { id },
    });

    if (!siswa) {
      throw new NotFoundException(
        'Siswa tidak ditemukan',
      );
    }

    const filesToDelete = [
      siswa.raporFile,
      siswa.sklFile,
      siswa.ijazahFile,
    ].filter(
      (filePath): filePath is string =>
        Boolean(filePath),
    );

    await this.siswaRepository.remove(siswa);

    await this.rabbitmqService.publishEvent(
      'siswa.deleted',
      { siswaId: siswa.id.toString(), nisn: siswa.nisn },
    );

    for (const filePath of filesToDelete) {
      const absolutePath = join(
        process.cwd(),
        filePath,
      );

      if (existsSync(absolutePath)) {
        try {
          unlinkSync(absolutePath);
        } catch {
          // ignore
        }
      }
    }

    return {
      status: 'success',
      message: 'Berhasil menghapus data',
      data: {
        message: 'Siswa berhasil dihapus',
      },
    };
  }

  async getStats(): Promise<
    ApiResponse<{
      total: number;
      aktif: number;
      lulus: number;
    }>
  > {
    const total =
      await this.siswaRepository.count();

    const aktif =
      await this.siswaRepository.count({
        where: {
          status: 'aktif',
        },
      });

    const lulus =
      await this.siswaRepository.count({
        where: {
          status: 'lulus',
        },
      });

    return {
      status: 'success',
      message: 'Berhasil ambil statistik',
      data: {
        total,
        aktif,
        lulus,
      },
    };
  }

  async exportExcel(): Promise<Buffer> {
    const data = await this.siswaRepository
      .createQueryBuilder('siswa')
      .orderBy('siswa.id', 'DESC')
      .getMany();

    return this.buildExcel(data);
  }

  async getDownloadFile(
    id: string,
    type: string,
  ): Promise<{
    filePath: string;
    fileName: string;
  }> {
    // UUID -> jangan parseInt
    const siswa = await this.siswaRepository.findOne({
      where: { id },
    });

    if (!siswa) {
      throw new NotFoundException(
        'Siswa tidak ditemukan',
      );
    }

    const storedPath =
      this.resolveStoredFilePath(
        siswa,
        type,
      );

    if (!storedPath) {
      throw new NotFoundException(
        'File tidak tersedia',
      );
    }

    const absolutePath = join(
      process.cwd(),
      storedPath,
    );

    if (!existsSync(absolutePath)) {
      throw new NotFoundException(
        'File tidak ditemukan',
      );
    }

    return {
      filePath: absolutePath,
      fileName:
        storedPath
          .split(/[\\/]/)
          .pop() ?? 'file.pdf',
    };
  }

  async uploadFile(
    id: string,
    type: string,
    file?: Express.Multer.File,
  ): Promise<ApiResponse<{ siswa: SiswaResponse }>> {
    // UUID -> jangan parseInt
    if (!['rapor', 'skl', 'ijazah'].includes(type)) {
      throw new BadRequestException(
        'Tipe file tidak valid. Gunakan: rapor, skl, ijazah',
      );
    }

    if (!file) {
      throw new BadRequestException(
        'File PDF wajib diunggah',
      );
    }

    const originalName =
      file.originalname.toLowerCase();

    const isPdf =
      file.mimetype === 'application/pdf' ||
      originalName.endsWith('.pdf');

    if (!isPdf) {
      throw new BadRequestException(
        'Hanya file PDF yang diperbolehkan',
      );
    }

    const siswa = await this.siswaRepository.findOne({
      where: { id },
    });

    if (!siswa) {
      throw new NotFoundException(
        'Siswa tidak ditemukan',
      );
    }

    const uploadsDir = join(
      process.cwd(),
      'uploads',
      'service-management',
      'siswa',
    );

    mkdirSync(uploadsDir, {
      recursive: true,
    });

    const fileName = `${type}_${Date.now()}.pdf`;

    const filePath = join(
      uploadsDir,
      fileName,
    );

    writeFileSync(filePath, file.buffer);

    const relativePath = [
      'uploads',
      'service-management',
      'siswa',
      fileName,
    ].join('/');

    if (type === 'rapor') {
      siswa.raporFile = relativePath;
    } else if (type === 'skl') {
      siswa.sklFile = relativePath;
    } else {
      siswa.ijazahFile = relativePath;
    }

    const saved =
      await this.siswaRepository.save(siswa);

    return {
      status: 'success',
      message: 'Berhasil upload file',
      data: {
        siswa: this.toResponse(saved),
      },
    };
  }

  private resolveStoredFilePath(
    siswa: SiswaEntity,
    type: string,
  ): string | null {
    if (type === 'rapor') {
      return siswa.raporFile;
    }

    if (type === 'skl') {
      return siswa.sklFile;
    }

    if (type === 'ijazah') {
      return siswa.ijazahFile;
    }

    return null;
  }
}
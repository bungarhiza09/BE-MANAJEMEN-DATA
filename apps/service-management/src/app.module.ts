import { Module } from '@nestjs/common';
import { ConfigModule, ConfigService } from '@nestjs/config';
import { APP_GUARD } from '@nestjs/core';
import { TypeOrmModule } from '@nestjs/typeorm';
import { GatewayInternalGuard } from './common/gateway-internal.guard';
import { resolveManagementDatabaseUrl } from './config/database.config';
import { GuruEntity } from './entities/guru.entity';
import { SiswaEntity } from './entities/siswa.entity';
import { GuruModule } from './modules/guru/guru.module';
import { RabbitmqModule } from './modules/rabbitmq/rabbitmq.module';
import { SiswaModule } from './modules/siswa/siswa.module';

@Module({
  imports: [
    ConfigModule.forRoot({ isGlobal: true, envFilePath: '.env' }),
    TypeOrmModule.forRootAsync({
      imports: [ConfigModule],
      inject: [ConfigService],
      useFactory: (configService: ConfigService) => {
        const nodeEnv = configService.get<string>('NODE_ENV');
        const forceSync = configService.get<string>('TYPEORM_SYNC') === 'true';
        return {
          type: 'postgres',
          url: resolveManagementDatabaseUrl(configService),
          entities: [GuruEntity, SiswaEntity],
          synchronize: forceSync || nodeEnv !== 'production',
          logging: nodeEnv !== 'production',
          autoLoadEntities: true,
        };
      },
    }),
    RabbitmqModule,
    GuruModule,
    SiswaModule,
  ],
  providers: [{ provide: APP_GUARD, useClass: GatewayInternalGuard }],
})
export class AppModule {}

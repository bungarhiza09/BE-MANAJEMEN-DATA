import {
  CanActivate,
  ExecutionContext,
  Injectable,
  UnauthorizedException,
} from '@nestjs/common';
import type { Request } from 'express';

/**
 * Guard standalone — memvalidasi X-Gateway-Secret dari api-gateway.
 * Tidak butuh @app/common dari monorepo.
 */
@Injectable()
export class GatewayInternalGuard implements CanActivate {
  canActivate(context: ExecutionContext): boolean {
    const req = context.switchToHttp().getRequest<Request>();
    const secret = process.env.INTERNAL_GATEWAY_SECRET;

    // Kalau INTERNAL_GATEWAY_SECRET tidak di-set, skip guard (dev mode)
    if (!secret) return true;

    const incoming = req.headers['x-gateway-secret'];
    if (!incoming || incoming !== secret) {
      throw new UnauthorizedException('Akses ditolak: bukan dari gateway');
    }

    return true;
  }
}
